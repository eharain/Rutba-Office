/**
 * An SVG file as shape layers (S91), when shapes would look the same as the
 * file does: polygon, polyline, line, rect, circle, ellipse, and path made of
 * straight lines, with their group transforms, fill, outline and even-odd
 * holes. Anything else in the file (a curve, words, a picture, a gradient, a
 * filter, a style sheet, a mark this does not know) and the answer is a
 * reason in place of shapes, and the caller keeps the file as a picture. It
 * never answers part of a file.
 *
 * The file is somebody else's, so it is read by the small strict reader here
 * and by nothing that could act on it: no script, no style sheet, no address
 * is followed, no DTD is read and no entity expanded beyond the five of XML
 * and characters by number, and its size, depth, shapes and corners all have
 * a limit.
 *
 * Pure: text in, layers out.
 */

import { FREEFORM, MOST_CORNERS, boxRings } from './freeform.js';
import { shapeExtent } from './svg-write.js';
import { readColour } from './svg-colour.js';

export const SVG_LIMITS = { text: 4_000_000, depth: 64, marks: 20_000, shapes: 400, corners: 20_000 };

class Refused extends Error {}
const refuse = (why) => { throw new Refused(why); };

// ── the marks of the file ────────────────────────────────────────────────────

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function plain(text) {
    if (!text.includes('&')) return text;
    return text.replace(/&([^;&\s]{0,12};?)/g, (_, name) => {
        const key = name.slice(0, -1);
        if (name.endsWith(';') && Object.hasOwn(ENTITIES, key)) return ENTITIES[key];
        const m = /^#(?:x([0-9a-f]{1,6})|(\d{1,7}));$/i.exec(name);
        const code = m ? parseInt(m[1] || m[2], m[1] ? 16 : 10) : 0;
        if (!code || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) refuse('entity');
        return String.fromCodePoint(code);
    });
}

const NAME = '[A-Za-z_][A-Za-z0-9_.:-]*';

/** The file as `{ name, attrs: Map, kids, text }`, the root of it. */
function readMarks(text) {
    if (typeof text !== 'string' || text.length > SVG_LIMITS.text) refuse('size');
    const open = new RegExp(`<(${NAME})`, 'y');
    const attr = new RegExp(`\\s+(${NAME})\\s*=\\s*(?:"([^"<]*)"|'([^'<]*)')`, 'y');
    const end = /\s*(\/?)>/y;
    const close = new RegExp(`</(${NAME})\\s*>`, 'y');
    const doctype = /<!DOCTYPE\s+svg(?:\s+(?:PUBLIC\s+(?:"[^"<>[]*"|'[^'<>[]*')|SYSTEM)\s+(?:"[^"<>[]*"|'[^'<>[]*'))?\s*>/y;
    const at = (re, i) => { re.lastIndex = i; return re.exec(text); };
    const stack = [];
    let root = null;
    let count = 0;
    let i = text.charCodeAt(0) === 0xfeff ? 1 : 0;
    while (i < text.length) {
        let next = text.indexOf('<', i);
        if (next < 0) next = text.length;
        if (next > i) {
            const words = text.slice(i, next);
            const top = stack[stack.length - 1];
            if (top) { if (top.name === 'title') top.text += plain(words); } else if (words.trim()) refuse('xml');
        }
        i = next;
        if (i >= text.length) break;
        if (text.startsWith('<!--', i)) {
            const stop = text.indexOf('-->', i + 4);
            if (stop < 0) refuse('xml');
            i = stop + 3;
        } else if (text.startsWith('<?', i)) {
            const stop = text.indexOf('?>', i + 2);
            // A style sheet named here would be fetched, and would change what is seen.
            if (stop < 0 || /^<\?xml-/i.test(text.slice(i, i + 8))) refuse('style');
            i = stop + 2;
        } else if (text.startsWith('<!', i)) {
            // The plain line old files start with is passed over, never fetched; one that declares anything is refused.
            const m = root ? null : at(doctype, i);
            if (!m) refuse('dtd');
            i += m[0].length;
        } else if (text.startsWith('</', i)) {
            const m = at(close, i);
            if (!m || !stack.length || stack.pop().name !== m[1]) refuse('xml');
            i += m[0].length;
        } else {
            const m = at(open, i);
            if (!m || (root && !stack.length)) refuse('xml');
            count += 1;
            if (count > SVG_LIMITS.marks || stack.length >= SVG_LIMITS.depth) refuse('size');
            i += m[0].length;
            const attrs = new Map();
            for (let a = at(attr, i); a; a = at(attr, i)) {
                if (attrs.has(a[1])) refuse('xml');
                attrs.set(a[1], plain(a[2] ?? a[3]));
                i += a[0].length;
            }
            const e = at(end, i);
            if (!e) refuse('xml');
            i += e[0].length;
            const mark = { name: m[1], attrs, kids: [], text: '' };
            if (stack.length) stack[stack.length - 1].kids.push(mark); else root = mark;
            if (!e[1]) stack.push(mark);
        }
    }
    if (!root || stack.length) refuse('xml');
    return root;
}

// ── numbers, lengths, transforms ─────────────────────────────────────────────

const NUMBER = '[+-]?(?:\\d+\\.?\\d*|\\.\\d+)(?:[eE][+-]?\\d+)?';
const WHOLE = new RegExp(`^${NUMBER}$`);

function number(value) {
    const s = String(value).trim();
    const n = WHOLE.test(s) ? Number(s) : NaN;
    if (!(Math.abs(n) <= 1e7)) refuse('number');
    return n;
}

/** A length in the file's own units; `whole` is what a percentage is a part of. */
function length(value, whole = null) {
    const s = String(value).trim();
    if (whole !== null && s.endsWith('%')) return (number(s.slice(0, -1)) * whole) / 100;
    return number(s.replace(/px$/i, ''));
}

const UNITS = { px: 1, pt: 4 / 3, pc: 16, mm: 96 / 25.4, cm: 96 / 2.54, in: 96, em: 16, ex: 8 };

/** A length of the file's root in pixels, or 0 for none (or a percentage, which has no size alone). */
export function svgLength(value) {
    const m = /^\s*([0-9.]+(?:e[-+]?\d+)?)\s*([a-z%]*)\s*$/i.exec(value || '');
    if (!m || m[2] === '%') return 0;
    const n = Number(m[1]) * (UNITS[m[2].toLowerCase() || 'px'] || 0);
    return Number.isFinite(n) && n > 0 ? n : 0;
}

const share = (value) => {
    const s = String(value).trim();
    return Math.max(0, Math.min(1, s.endsWith('%') ? number(s.slice(0, -1)) / 100 : number(s)));
};

/** Commands and numbers in the order they stand, commas where commas may be. `letters` are the commands allowed. */
function tokens(value, letters) {
    const re = new RegExp(`([A-Za-z])|(${NUMBER})|(\\s+)|(,)`, 'y');
    const out = [];
    let comma = false;
    let numberLast = false;
    for (let i = 0; i < value.length;) {
        re.lastIndex = i;
        const m = re.exec(value);
        if (!m) refuse('number');
        i += m[0].length;
        if (m[3]) continue;
        if (m[4]) { if (comma || !numberLast) refuse('number'); comma = true; continue; }
        if (m[1]) {
            if (comma) refuse('number');
            if (!letters.includes(m[1])) refuse(/^[CcSsQqTtAa]$/.test(m[1]) ? 'curve' : 'number');
            out.push(m[1]);
            numberLast = false;
        } else { out.push(number(m[2])); numberLast = true; comma = false; }
    }
    if (comma) refuse('number');
    return out;
}

const times = ([a, b, c, d, e, f], [g, h, i, j, k, l]) => [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * l + e, b * k + d * l + f];
const apply = ([a, b, c, d, e, f], [x, y]) => [a * x + c * y + e, b * x + d * y + f];
const rad = (deg) => (deg * Math.PI) / 180;

function transformOf(value) {
    if (value.length > 4000) refuse('size');
    let m = [1, 0, 0, 1, 0, 0];
    let rest = value.trim();
    while (rest) {
        const step = /^(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^()]*)\)\s*,?\s*/.exec(rest);
        if (!step) refuse('transform');
        rest = rest.slice(step[0].length);
        const n = tokens(step[2], '');
        const count = { matrix: [6], translate: [1, 2], scale: [1, 2], rotate: [1, 3], skewX: [1], skewY: [1] }[step[1]];
        if (!count.includes(n.length)) refuse('transform');
        const cos = Math.cos(rad(n[0]));
        const sin = Math.sin(rad(n[0]));
        const by = {
            matrix: () => n,
            translate: () => [1, 0, 0, 1, n[0], n[1] || 0],
            scale: () => [n[0], 0, 0, n[1] ?? n[0], 0, 0],
            rotate: () => times(times([1, 0, 0, 1, n[1] || 0, n[2] || 0], [cos, sin, -sin, cos, 0, 0]), [1, 0, 0, 1, -(n[1] || 0), -(n[2] || 0)]),
            skewX: () => [1, 0, Math.tan(rad(n[0])), 1, 0, 0],
            skewY: () => [1, Math.tan(rad(n[0])), 0, 1, 0, 0],
        }[step[1]]();
        m = times(m, by);
    }
    return m;
}

// ── how a mark is painted ────────────────────────────────────────────────────

const START = { fill: '#000000', 'fill-opacity': '1', 'fill-rule': 'nonzero', stroke: 'none', 'stroke-opacity': '1', 'stroke-width': '1', 'stroke-linejoin': 'miter', 'stroke-miterlimit': '4', 'stroke-linecap': 'butt', 'stroke-dasharray': 'none', 'stroke-dashoffset': '0', visibility: 'visible' };
const OWN = { opacity: '1', display: 'inline' };
/** Said by many files at the value that changes nothing; at any other, the file is a picture. */
const ONLY = {
    marker: /^none$/, 'marker-start': /^none$/, 'marker-mid': /^none$/, 'marker-end': /^none$/,
    'clip-path': /^none$/, mask: /^none$/, filter: /^none$/, 'vector-effect': /^none$/,
    'mix-blend-mode': /^normal$/, isolation: /^(auto|isolate)$/, 'shape-rendering': /^(auto|geometricPrecision)$/, 'paint-order': /^(normal|fill\b.*)$/,
};
/** Never seen on a shape. */
const NO_MATTER = /^(-inkscape-.*|font|font-.*|text-.*|letter-spacing|word-spacing|writing-mode|direction|unicode-bidi|line-height|white-space|dominant-baseline|alignment-baseline|baseline-shift|kerning|glyph-.*|stop-(color|opacity)|flood-(color|opacity)|lighting-color|color|color-(rendering|profile|interpolation|interpolation-filters)|solid-(color|opacity)|clip-rule|image-rendering|overflow|cursor|pointer-events|enable-background|shape-(padding|margin|inside)|inline-size)$/;
const NO_MATTER_ATTR = /^(id|class|lang|tabindex|role|aria-[a-z]+|data-[a-z0-9-]+|xmlns)$/;

const isStyle = (key) => Object.hasOwn(START, key) || Object.hasOwn(OWN, key) || Object.hasOwn(ONLY, key) || NO_MATTER.test(key);

/** What a mark says of its paint, over what it is given by the ones round it; `own` are its other attributes. */
function styleOf(mark, given, own) {
    const said = new Map();
    for (const [key, value] of mark.attrs) {
        if (key === 'style' || own.includes(key) || key.includes(':') || NO_MATTER_ATTR.test(key)) continue;
        if (!isStyle(key)) refuse('attribute');
        said.set(key, value.trim());
    }
    const sheet = mark.attrs.get('style');
    if (sheet) {
        // An address, an escape, a comment or a rule that outranks others: a style this does not weigh.
        if (/[\\@!{}]|\/\*|url\s*\(|var\s*\(/i.test(sheet)) refuse('style');
        for (const part of sheet.split(';')) {
            if (!part.trim()) continue;
            const m = /^\s*([a-z-]+)\s*:\s*(.+?)\s*$/is.exec(part);
            const key = m?.[1].toLowerCase();
            if (!m || !isStyle(key)) refuse('style');
            said.set(key, m[2]);
        }
    }
    const next = { ...given, ...OWN };
    for (const [key, value] of said) {
        if (NO_MATTER.test(key)) continue;
        if (Object.hasOwn(ONLY, key)) { if (!ONLY[key].test(value)) refuse('effect'); } else next[key] = value;
    }
    return next;
}

function colour(value, solid) {
    if (value === 'none') return null;
    const read = readColour(value);
    if (!read) refuse('colour');
    const alpha = read.alpha * solid;
    return alpha > 0 ? { hex: read.hex, alpha } : null;
}

const oneOf = (value, list) => (list.includes(value) ? value : refuse('style'));

/** A mark's fill and outline, or null when neither can be seen. */
function paintOf(style, veil) {
    const fill = colour(style.fill, share(style['fill-opacity']));
    const width = length(style['stroke-width']);
    if (width < 0) refuse('number');
    const line = width > 0 ? colour(style.stroke, share(style['stroke-opacity'])) : null;
    if (veil <= 0 || style.visibility !== 'visible' || (!fill && !line)) {
        oneOf(style.visibility, ['visible', 'hidden', 'collapse']);
        return null;
    }
    // Seen through as one: a layer's fill shows through its own outline, and these would not.
    if (veil < 1 && fill && line) refuse('opacity');
    const paint = { rule: oneOf(style['fill-rule'], ['nonzero', 'evenodd']), fill, line };
    const opacity = Math.max(fill ? fill.alpha : 0, line ? line.alpha : 0);
    paint.opacity = +(opacity * veil).toFixed(4);
    const said = (c) => (c.alpha >= opacity ? c.hex : `rgba(${[1, 3, 5].map((i) => parseInt(c.hex.slice(i, i + 2), 16)).join(', ')}, ${+(c.alpha / opacity).toFixed(4)})`);
    if (fill) paint.fill = { kind: 'solid', color: said(fill) };
    if (!line) return paint;
    if (length(style['stroke-dashoffset']) !== 0) refuse('dash');
    const dash = style['stroke-dasharray'] === 'none' ? [] : tokens(style['stroke-dasharray'].replace(/px\b/gi, ''), '');
    if (dash.some((n) => n < 0)) refuse('dash');
    const miter = number(style['stroke-miterlimit']);
    if (miter < 1 || miter > 100) refuse('number');
    paint.line = {
        color: said(line), width, dash,
        join: oneOf(style['stroke-linejoin'], ['miter', 'round', 'bevel']), miter,
        cap: oneOf(style['stroke-linecap'], ['butt', 'round', 'square']),
    };
    return paint;
}

// ── outlines ─────────────────────────────────────────────────────────────────

const pairs = (n) => {
    if (n.length % 2) refuse('number');
    return Array.from({ length: n.length / 2 }, (_, i) => [n[i * 2], n[i * 2 + 1]]);
};

/** A path of straight lines as its outlines: `{ points, closed }` each. */
function pathRings(d) {
    const list = tokens(d, 'MmLlHhVvZz');
    const rings = [];
    let ring = null;
    let at = [0, 0];
    let i = 0;
    if (list.length && !/^m$/i.test(list[0])) refuse('number');
    while (i < list.length) {
        const command = list[i];
        if (typeof command !== 'string') refuse('number');
        i += 1;
        const n = [];
        while (typeof list[i] === 'number') { n.push(list[i]); i += 1; }
        const kind = command.toUpperCase();
        const near = command !== kind;
        if (kind === 'Z') {
            if (n.length || !ring) refuse('number');
            ring.closed = true;
            at = ring.points[0];
            // What follows without a move of its own starts where this one did.
            ring = { points: [at], closed: false, again: true };
            continue;
        }
        if (!n.length) refuse('number');
        const steps = kind === 'H' ? n.map((x) => [x, null]) : kind === 'V' ? n.map((y) => [null, y]) : pairs(n);
        steps.forEach(([x, y], k) => {
            at = near ? [at[0] + (x ?? 0), at[1] + (y ?? 0)] : [x ?? at[0], y ?? at[1]];
            if (kind === 'M' && !k) { ring = { points: [at], closed: false }; rings.push(ring); return; }
            if (ring.again) { rings.push(ring); delete ring.again; }
            ring.points.push(at);
        });
    }
    return rings;
}

const same = (p, q) => Math.abs(p[0] - q[0]) < 1e-9 && Math.abs(p[1] - q[1]) < 1e-9;

/** Outlines as a layer keeps them: `{ rings, open }`, or null for one with nothing to see. */
function kept(outlines, line) {
    const rings = [];
    const ends = new Set();
    for (const { points, closed } of outlines) {
        const ring = points.filter((p, i) => !i || !same(p, points[i - 1]));
        // Without an outline to draw, an open one fills as if it were closed.
        const shut = closed || !line;
        while (shut && ring.length > 1 && same(ring[0], ring[ring.length - 1])) ring.pop();
        if (ring.length < 2) {
            // A dot, which round and square ends show.
            if (line && line.cap !== 'butt') refuse('dot');
            continue;
        }
        rings.push(ring);
        ends.add(shut);
    }
    if (ends.size > 1) refuse('mixed');
    if (rings.reduce((n, r) => n + r.length, 0) > MOST_CORNERS) refuse('size');
    return rings.length ? { rings, open: ends.has(false) } : null;
}

const GEOMETRY = { g: [], polygon: ['points'], polyline: ['points'], line: ['x1', 'y1', 'x2', 'y2'], rect: ['x', 'y', 'width', 'height', 'rx', 'ry'], circle: ['cx', 'cy', 'r'], ellipse: ['cx', 'cy', 'rx', 'ry'], path: ['d'] };

/** A mark's outline: rings of corners, or a box for a rectangle and an ellipse. Null when it shows nothing. */
function outlineOf(mark, line, view) {
    const get = (key, whole = null, none = 0) => { const v = mark.attrs.get(key); return v === undefined ? none : length(v, whole); };
    const size = (key, whole) => { const v = mark.attrs.get(key) === 'auto' ? null : get(key, whole, null); if (v !== null && v < 0) refuse('number'); return v; };
    switch (mark.name) {
        case 'polygon': case 'polyline':
            return kept([{ points: pairs(tokens(mark.attrs.get('points') || '', '')), closed: mark.name === 'polygon' }], line);
        case 'path': return kept(pathRings(mark.attrs.get('d') || ''), line);
        case 'line': return line ? kept([{ points: [[get('x1', view.w), get('y1', view.h)], [get('x2', view.w), get('y2', view.h)]], closed: false }], line) : null;
        case 'rect': {
            const w = size('width', view.w);
            const h = size('height', view.h);
            if (!w || !h) return null;
            const rx = size('rx', view.w);
            const ry = size('ry', view.h);
            const r = [Math.min(rx ?? ry ?? 0, w / 2), Math.min(ry ?? rx ?? 0, h / 2)];
            const radius = r[0] && r[1] ? r[0] : 0;
            if (radius && Math.abs(r[0] - r[1]) > 1e-6) refuse('curve');
            return { geometry: 'rect', x: get('x', view.w) + w / 2, y: get('y', view.h) + h / 2, w, h, radius };
        }
        default: {
            const rx = mark.name === 'circle' ? size('r') : size('rx', view.w);
            const ry = mark.name === 'circle' ? rx : size('ry', view.h);
            if (rx === 0 || ry === 0 || (rx === null && ry === null)) return null;
            return { geometry: 'ellipse', x: get('cx', view.w), y: get('cy', view.h), w: 2 * (rx ?? ry), h: 2 * (ry ?? rx), radius: 0 };
        }
    }
}

// ── the whole file ───────────────────────────────────────────────────────────

/** Marks that show nothing by themselves. A style, a script or an animation in one still counts, so those are looked for everywhere. */
const UNSEEN = new Set(['title', 'desc', 'metadata', 'defs']);
const ACTS = /(?:^|:)(style|script|animate\w*|set|handler|listener|foreignObject)$/i;
const SVG_NS = 'http://www.w3.org/2000/svg';

function checkMarks(root) {
    const prefixes = new Set();
    const all = [root];
    for (let i = 0; i < all.length; i++) {
        const mark = all[i];
        if (ACTS.test(mark.name)) refuse('active');
        for (const [key, value] of mark.attrs) {
            if (key.startsWith('xmlns:') && value === SVG_NS) prefixes.add(key.slice(6));
            if (/^on/i.test(key)) refuse('active');
        }
        for (const kid of mark.kids) all.push(kid);
    }
    // The same marks under another name are marks all the same.
    if (all.some((m) => m.name.includes(':') && prefixes.has(m.name.split(':')[0]))) refuse('prefix');
}

function viewOf(root) {
    const box = root.attrs.get('viewBox');
    if (box === undefined) return null;
    const n = tokens(box.trim(), '');
    if (n.length !== 4 || !(n[2] > 0 && n[3] > 0)) refuse('number');
    return { x: n[0], y: n[1], w: n[2], h: n[3] };
}

/** The size the file gives itself, not rounded: the edges a picture of it is cut at. */
function ownSize(root, view, fit) {
    const side = (name) => {
        const value = root.attrs.get(name);
        if (value === undefined || value.trim().endsWith('%')) return 0;
        // Lengths by the letter follow the file's own type size.
        const n = /e[mx]\s*$/i.test(value) ? 0 : svgLength(value);
        return n || refuse('number');
    };
    const width = side('width');
    const height = side('height');
    if (width && height) return { width, height };
    if (!view) return width || height ? refuse('fit') : { width: 300, height: 150 };
    if (fit === 'none') refuse('fit');
    if (width) return { width, height: (width * view.h) / view.w };
    return height ? { width: (height * view.w) / view.h, height } : { width: view.w, height: view.h };
}

/**
 * What an SVG file holds, as `{ marks, own, view, fit }` for `svgLayers`, or
 * `{ reason }` when it is to stay a picture.
 */
export function readSvg(text) {
    try {
        const root = readMarks(text);
        if (root.name !== 'svg' || root.attrs.get('xmlns') !== SVG_NS) refuse('xml');
        checkMarks(root);
        const view = viewOf(root);
        const fit = root.attrs.get('preserveAspectRatio')?.trim() || 'xMidYMid';
        if (!/^(none|xMidYMid(\s+meet)?)$/.test(fit)) refuse('fit');
        const own = ownSize(root, view, fit);
        const marks = [];
        let corners = 0;
        const walk = (mark, given, matrix, veil) => {
            let seen = 0;
            for (const kid of mark.kids) {
                if (kid.name.includes(':') || UNSEEN.has(kid.name)) continue;
                const says = Object.hasOwn(GEOMETRY, kid.name) ? GEOMETRY[kid.name] : refuse('kind');
                if (kid.attrs.has('xmlns') && kid.attrs.get('xmlns') !== SVG_NS) refuse('xml');
                const style = styleOf(kid, given, [...says, 'transform']);
                if (style.display === 'none') continue;
                const m = kid.attrs.has('transform') ? times(matrix, transformOf(kid.attrs.get('transform'))) : matrix;
                const solid = share(style.opacity);
                if (kid.name === 'g') {
                    const inside = walk(kid, style, m, veil * solid);
                    // Shapes seen through together hide one another first; as layers they would not.
                    if (solid < 1 && solid > 0 && inside > 1) refuse('opacity');
                    seen += inside;
                    continue;
                }
                if (kid.kids.some((k) => !k.name.includes(':') && !UNSEEN.has(k.name))) refuse('kind');
                const paint = paintOf(style, veil * solid);
                const shape = paint && outlineOf(kid, paint.line, view || { w: 0, h: 0 });
                if (!shape) continue;
                if (!view && [...kid.attrs].some(([k, v]) => says.includes(k) && v.trim().endsWith('%'))) refuse('number');
                corners += shape.rings ? shape.rings.reduce((n, r) => n + r.length, 0) : 4;
                const name = (kid.kids.find((k) => k.name === 'title')?.text || '').replace(/\s+/g, ' ').trim().slice(0, 200);
                marks.push({ shape, paint, matrix: m, name });
                if (marks.length > SVG_LIMITS.shapes || corners > SVG_LIMITS.corners) refuse('size');
                seen += 1;
            }
            return seen;
        };
        const style = styleOf(root, START, ['x', 'y', 'width', 'height', 'viewBox', 'preserveAspectRatio', 'version', 'baseProfile', 'zoomAndPan', 'contentScriptType', 'contentStyleType']);
        if (style.display === 'none' || share(style.opacity) !== 1) refuse('opacity');
        walk(root, style, [1, 0, 0, 1, 0, 0], 1);
        if (!marks.length) refuse('empty');
        return { marks, own, view, fit: fit === 'none' ? 'none' : 'meet' };
    } catch (err) {
        if (err instanceof Refused || err instanceof RangeError) return { reason: err instanceof Refused ? err.message : 'size' };
        throw err;
    }
}

const round = (n, places = 6) => +n.toFixed(places) || 0;

/** One mark as a shape layer on a canvas, through `m`, the way from the file's units to the canvas's pixels. */
function layerOf({ shape, paint, name }, m, canvas) {
    const [a, b, c, d] = m;
    const sx = Math.hypot(a, b);
    if (!(sx > 1e-9)) refuse('transform');
    const cos = a / sx;
    const sin = b / sx;
    // Any transform is a stretch, then a lean, then a turn, and a layer has all three.
    const sy = cos * d - sin * c;
    if (!(Math.abs(sy) > 1e-9)) refuse('transform');
    const skewX = (Math.atan(-(cos * c + sin * d) / sy) * 180) / Math.PI;
    if (Math.abs(skewX) > 79) refuse('transform');
    const even = Math.abs(sx - Math.abs(sy)) <= sx * 1e-4;
    const layer = { rot: round((Math.atan2(sin, cos) * 180) / Math.PI), ...(Math.abs(skewX) > 1e-4 ? { skewX: round(skewX) } : {}) };
    const out = { type: 'shape', ...(name ? { label: name } : {}), fill: paint.fill, stroke: null, shadow: null, ...(paint.opacity < 1 ? { opacity: paint.opacity } : {}) };
    if (paint.line) {
        const { color, width, dash, join, miter, cap } = paint.line;
        // An outline stretched more one way than the other is not one of ours, and the painter draws none thinner than a pixel.
        if (!even || width * sx < 1 - 1e-6) refuse('stroke');
        if (dash.some((n) => n * sx < 1 - 1e-6)) refuse('dash');
        if (dash.length && shape.geometry && sy < 0) refuse('dash');
        const part = (n) => round((n * sx) / canvas.width, 8);
        out.stroke = {
            color, width: part(width),
            ...(dash.length ? { kind: 'dash', dash: dash.map(part) } : {}),
            join, ...(join === 'miter' ? { miter } : {}), ...(cap !== 'butt' ? { cap } : {}),
        };
    }
    if (shape.geometry) {
        if (shape.radius && !even) refuse('curve');
        const [x, y] = apply(m, [shape.x, shape.y]);
        const w = shape.w * sx;
        const h = shape.h * Math.abs(sy);
        Object.assign(out, { geometry: shape.geometry, fx: round(x / canvas.width), fy: round(y / canvas.height), fw: round(w / canvas.width), fh: round(h / canvas.height) });
        if (!(out.fw > 0 && out.fh > 0)) refuse('size');
        if (shape.radius) out.radius = round(Math.min(0.5, (shape.radius * sx) / Math.min(w, h)));
    } else {
        const rings = shape.rings.map((ring) => ring.map(([x, y]) => [x * sx, y * sy]));
        Object.assign(out, { geometry: FREEFORM, ...boxRings(rings, canvas, { at: [m[4], m[5]], layer }) });
        if (shape.open) out.open = true;
        if (paint.rule === 'evenodd') out.rule = 'evenodd';
    }
    if (layer.rot) out.rot = layer.rot;
    if (layer.skewX) out.skewX = layer.skewX;
    return out;
}

/**
 * The shape layers of a file `readSvg` read, bottom first, or null when they
 * would not look the same at this size. `box` is where the file is put on the
 * canvas in canvas pixels (the whole of it when left out). A file put on part
 * of a canvas has to stay inside its own edges, because a picture of it would
 * be cut there.
 */
export function svgLayers(read, canvas, box = null) {
    if (!read?.marks) return null;
    const { x, y, width, height } = box || { x: 0, y: 0, ...canvas };
    const { own } = read;
    const kx = width / own.width;
    let ky = height / own.height;
    // Whole pixels leave the two a hair apart; that is one size, not a stretch.
    if (Math.abs(kx * own.height - height) <= 0.75) ky = kx;
    let to = [kx, 0, 0, ky, x, y];
    if (read.view) {
        const { view } = read;
        let vx = own.width / view.w;
        let vy = own.height / view.h;
        if (read.fit !== 'none') vx = vy = Math.min(vx, vy);
        to = times(to, [vx, 0, 0, vy, (own.width - view.w * vx) / 2 - view.x * vx, (own.height - view.h * vy) / 2 - view.y * vy]);
    }
    try {
        return read.marks.map((mark) => {
            const layer = layerOf(mark, times(to, mark.matrix), canvas);
            if (box) {
                const e = shapeExtent(layer, canvas);
                if (e.x < x - 0.5 || e.y < y - 0.5 || e.x + e.w > x + width + 0.5 || e.y + e.h > y + height + 0.5) refuse('outside');
            }
            return layer;
        });
    } catch (err) {
        if (err instanceof Refused) return null;
        throw err;
    }
}
