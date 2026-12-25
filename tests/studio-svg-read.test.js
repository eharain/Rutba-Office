// An SVG opened as shapes (S91): what we write opens again with the same
// corners; polygons, polylines, rectangles and straight paths land where the
// file puts them, through its groups; and a file that holds anything else, or
// that means harm, is never read as shapes and stays a picture.
import test from 'node:test';
import assert from 'node:assert/strict';
import { FREEFORM, boxRings, canvasRings } from '../packages/studio/src/freeform.js';
import { applyLayerPatches, paintFrame } from '../packages/studio/src/index.js';
import { svgParts, writeSvg } from '../packages/studio/src/svg-write.js';
import { SVG_LIMITS, readSvg, svgLayers } from '../packages/studio/src/svg-read.js';

const SIZE = { width: 1000, height: 500 };
const svg = (inside, root = 'width="1000" height="500"') => `<svg xmlns="http://www.w3.org/2000/svg" ${root}>${inside}</svg>`;
const layersOf = (text, canvas = SIZE, box = null) => {
  const read = readSvg(text);
  assert.equal(read.reason, undefined, `${read.reason}: ${text.slice(0, 200)}`);
  return svgLayers(read, canvas, box);
};
const near = (got, want, within = 0.02) => {
  assert.equal(got.length, want.length);
  got.forEach((p, i) => assert.ok(Math.hypot(p[0] - want[i][0], p[1] - want[i][1]) < within, `corner ${i}: ${p} for ${want[i]}`));
};
const cornersOf = (layer, canvas = SIZE) => canvasRings(layer, canvas);
const reason = (text) => readSvg(text).reason;

test('S91: an SVG we wrote opens again with the same corners, holes, fill, outline, turn and opacity', () => {
  const own = (id, rings, more) => ({ id, type: 'shape', geometry: FREEFORM, shadow: false, ...boxRings(rings, SIZE, more), ...more?.layer, ...more?.has });
  const patches = [
    own('a', [[[100, 50], [300, 80], [200, 250]]], { has: { name: 'A <b> & "c"', fill: { kind: 'solid', color: '#ff0000' } } }),
    own('b', [[[-100, -50], [100, -80], [40, 90]]], { at: [500, 250], layer: { rot: 30, skewX: 20 }, has: { fill: { kind: 'solid', color: '#00ff00' }, opacity: 0.5 } }),
    own('c', [[[600, 100], [800, 100], [800, 300], [600, 300]], [[650, 150], [700, 150], [700, 200]]], { has: { rule: 'evenodd', fill: { kind: 'solid', color: '#0000ff' }, stroke: { color: '#111111', width: 0.004 } } }),
    own('d', [[[50, 400], [150, 300], [250, 450]]], { has: { open: true, fill: null, stroke: { color: '#222222', width: 0.01, dash: [0.02, 0.01] } } }),
  ];
  const plan = { W: SIZE.width, H: SIZE.height, layers: [], opts: {} };
  applyLayerPatches(plan, patches);
  const back = layersOf(writeSvg(plan, svgParts(plan)));
  assert.equal(back.length, 4);
  back.forEach((layer, i) => cornersOf(layer).forEach((ring, k) => near(ring, cornersOf(patches[i])[k])));
  assert.deepEqual(back.map((l) => l.fill?.color || null), ['#ff0000', '#00ff00', '#0000ff', null]);
  assert.equal(back[0].label, 'A <b> & "c"');
  assert.ok(Math.abs(back[1].rot - 30) < 0.01 && Math.abs(back[1].skewX - 20) < 0.01 && back[1].opacity === 0.5);
  assert.equal(back[2].rule, 'evenodd');
  assert.equal(back[2].stroke.join, 'round');
  assert.equal(back[3].open, true);
  assert.deepEqual([back[3].stroke.width, ...back[3].stroke.dash], [0.01, 0.02, 0.01]);
});

test('S91: polygon, polyline, rectangle, line and straight paths land where the file puts them', () => {
  const [a, b, c, d, e] = layersOf(svg(`
    <polygon points="10,20 30-40,50 60"/>
    <polyline points="10 20, 30 40, 50 20" fill="none" stroke="red" stroke-width="3"/>
    <rect x="100" y="50" width="200" height="100" rx="10" fill="#abc"/>
    <line x1="5" y1="6" x2="70" y2="80" stroke="blue"/>
    <path d="m10 10 20 0v30H10zm100,0h10v10h-10z M300 300L400 300 400 400"/>`));
  near(cornersOf(a)[0], [[10, 20], [30, -40], [50, 60]]);
  assert.equal(a.fill.color, '#000000');
  assert.equal(b.open, true);
  assert.deepEqual([b.fill, b.stroke.color, b.stroke.width, b.stroke.join, b.stroke.miter], [null, '#ff0000', 0.003, 'miter', 4]);
  assert.deepEqual([c.geometry, c.fx, c.fy, c.fw, c.fh, c.radius, c.fill.color], ['rect', 0.2, 0.2, 0.2, 0.2, 0.1, '#aabbcc']);
  near(cornersOf(d)[0], [[5, 6], [70, 80]]);
  const rings = cornersOf(e);
  near(rings[0], [[10, 10], [30, 10], [30, 40], [10, 40]]);
  near(rings[1], [[110, 10], [120, 10], [120, 20], [110, 20]]);
  near(rings[2], [[300, 300], [400, 300], [400, 400]]);
});

test('S91: transforms of groups are followed: move, size, turn, lean, mirror and a matrix, one in another', () => {
  const [a, b, c, d] = layersOf(svg(`
    <g transform="translate(100 50)"><g transform="rotate(90) scale(2 3)"><polygon points="0,0 10,0 0,10"/></g></g>
    <polygon transform="matrix(1 .5 -.25 2 300 40)" points="0,0 40,0 0,40"/>
    <polygon transform="translate(600) scale(-1 1) skewX(30)" points="0,0 40,0 0,40"/>
    <rect transform="rotate(45 200 200)" x="150" y="180" width="100" height="40"/>`));
  near(cornersOf(a)[0], [[100, 50], [100, 70], [70, 50]]);
  near(cornersOf(b)[0], [[300, 40], [340, 60], [290, 120]]);
  near(cornersOf(c)[0], [[600, 0], [560, 0], [600 - 40 * Math.tan(Math.PI / 6), 40]]);
  assert.deepEqual([d.geometry, d.rot, d.fx, d.fy, d.fw, d.fh], ['rect', 45, 0.2, 0.4, 0.1, 0.08]);
});

test('S91: the view box, the chosen size and a place on another picture are counted', () => {
  const file = svg('<polygon points="10,10 20,10 20,20" stroke="red" stroke-width="2"/>', 'viewBox="5 5 20 20" width="200" height="100"');
  const [whole] = layersOf(file, { width: 400, height: 200 });
  near(cornersOf(whole, { width: 400, height: 200 })[0], [[150, 50], [250, 50], [250, 150]]);
  assert.equal(whole.stroke.width, 0.05);
  const [put] = layersOf(file, SIZE, { x: 100, y: 40, width: 200, height: 100 });
  near(cornersOf(put)[0], [[175, 65], [225, 65], [225, 115]]);
  // A size that is not whole pixels is not rounded before it is scaled.
  const tiny = layersOf(svg('<rect width="1.5" height="1"/>', 'viewBox="0 0 1.5 1"'), { width: 300, height: 200 });
  assert.deepEqual([tiny[0].fw, tiny[0].fh, tiny[0].fx, tiny[0].fy], [1, 1, 0.5, 0.5]);
  // Past the file's own edge a picture of it would be cut.
  assert.equal(svgLayers(readSvg(svg('<rect x="-10" width="50" height="50"/>')), SIZE, { x: 10, y: 10, width: 500, height: 250 }), null);
  assert.ok(svgLayers(readSvg(svg('<rect x="-10" width="50" height="50"/>')), SIZE));
});

test('S91: fill, outline and opacity come from the attributes, the style and the groups round a shape', () => {
  const [a, b, c, d] = layersOf(svg(`
    <g fill="lime" stroke="navy" stroke-width="4" stroke-linejoin="bevel" stroke-linecap="square">
      <polygon points="10,10 90,10 90,90"/>
      <polygon points="10,10 90,10 90,90" fill="red" style="fill: rgb(1, 2, 3); stroke: none; -inkscape-stroke: none"/>
    </g>
    <g opacity=".5"><polygon points="10,10 90,10 90,90" fill-opacity=".5"/></g>
    <polygon points="10,10 90,10 90,90" fill="#ff000080" stroke="#00ff00" stroke-width="2"/>
    <polygon points="10,10 90,10 90,90" display="none"/><g visibility="hidden"><rect width="9" height="9"/></g>
    <polygon points="10,10 90,10 90,90" fill="none"/>`));
  assert.deepEqual([a.fill.color, a.stroke.color, a.stroke.join, a.stroke.cap], ['#00ff00', '#000080', 'bevel', 'square']);
  assert.deepEqual([b.fill.color, b.stroke], ['#010203', null]);
  assert.equal(c.opacity, 0.25);
  assert.deepEqual([d.opacity, d.fill.color, d.stroke.color], [undefined, 'rgba(255, 0, 0, 0.502)', '#00ff00']);
});

test('S91: a file with anything that is not a plain shape is not read as shapes', () => {
  const p = '<polygon points="1,1 90,10 50,90"/>';
  const cases = {
    'a curve': '<path d="M0 0C1 1 2 2 3 3"/>', 'an arc': '<path d="M0 0A5 5 0 0 1 9 9"/>',
    words: '<text x="5" y="5">hello</text>', 'a picture': '<image href="data:image/png;base64,AA=="/>',
    'a style sheet': '<style>polygon{fill:red}</style>', 'a style sheet in defs': '<defs><style>polygon{fill:red}</style></defs>',
    'a gradient fill': '<polygon points="1,1 9,1 5,9" fill="url(#g)"/>', 'a use': '<use href="#a"/>',
    'a filter': '<g filter="url(#f)"><rect width="5" height="5"/></g>', 'a mask': '<rect width="5" height="5" style="mask:url(#m)"/>',
    'a marker': '<polyline points="1,1 9,9" stroke="red" marker-end="url(#m)"/>',
    'an unknown attribute': '<rect width="5" height="5" transform-origin="center"/>', 'an unknown style': '<rect width="5" height="5" style="translate: 5px"/>',
    'an unknown colour': '<rect width="5" height="5" fill="currentColor"/>', 'a unit': '<rect width="5mm" height="5"/>',
    'shapes seen through together': '<g opacity=".5"><rect width="5" height="5"/><rect width="9" height="9"/></g>',
    'a shape seen through with its outline': '<rect width="50" height="50" stroke="red" opacity=".5"/>',
    'bad numbers': '<polygon points="1,1 9,1 5"/>', 'a path that does not start': '<path d="L5 5 9 9"/>', 'an unknown kind': '<star/>',
    'the same marks under a prefix': '<x:rect xmlns:x="http://www.w3.org/2000/svg" width="5" height="5"/>',
  };
  for (const [name, inside] of Object.entries(cases)) assert.ok(reason(svg(p + inside)), name);
  assert.equal(reason(svg('')), 'empty');
  assert.ok(reason('<html xmlns="http://www.w3.org/1999/xhtml"/>') && reason('not a file') && reason('') && reason(null));
  // An outline thinner than a pixel, or stretched more one way than the other, would not look the same.
  assert.equal(svgLayers(readSvg(svg('<rect width="50" height="50" stroke="red" stroke-width=".5"/>')), SIZE), null);
  assert.equal(svgLayers(readSvg(svg('<rect width="50" height="50" stroke="red" stroke-width="5" transform="scale(1 2)"/>')), SIZE), null);
});

test('S91: marks that show nothing are passed over: comments, titles, metadata and another program\'s own', () => {
  const [a] = layersOf(`\ufeff<?xml version="1.0" encoding="UTF-8"?>
    <!-- made elsewhere --><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">
    <svg xmlns="http://www.w3.org/2000/svg" xmlns:inkscape="http://www.inkscape.org/namespaces/inkscape" xmlns:sodipodi="http://sodipodi.sourceforge.net/DTD/sodipodi-0.dtd" width="1000" height="500" version="1.1" id="svg1" xml:space="preserve" inkscape:version="1.3">
    <sodipodi:namedview id="n" pagecolor="#ffffff"/><title>File</title><metadata><rdf>x</rdf></metadata><defs id="d"/>
    <g inkscape:label="Layer 1" id="layer1"><rect id="r" class="k" width="50" height="50"><title>One &amp; two &#x41;</title></rect></g></svg>`);
  assert.equal(a.label, 'One & two A');
});

test('S91: a harmful SVG is refused: script, entities, a DTD, an outside style sheet, and sizes past the limits', () => {
  const p = '<rect width="50" height="50"/>';
  const doc = svg(p);
  assert.equal(readSvg(doc).reason, undefined);
  for (const [name, text] of Object.entries({
    script: svg(`${p}<script>alert(1)</script>`), 'script in defs': svg(`${p}<defs><script/></defs>`), 'an event': svg('<rect width="50" height="50" onclick="x()"/>'),
    animation: svg('<rect width="50" height="50"><animate attributeName="x" to="9"/></rect>'),
    'a set in metadata': svg(`${p}<metadata><set/></metadata>`),
    entities: `<!DOCTYPE svg [<!ENTITY a "aaaa"><!ENTITY b "&a;&a;">]>${doc}`, 'an outside entity': `<!DOCTYPE svg [<!ENTITY x SYSTEM "file:///c:/windows/win.ini">]>${doc}`,
    'an unknown entity': svg('<rect width="&w;" height="5"/>'), 'a style sheet by address': `<?xml-stylesheet href="http://x.test/a.css"?>${doc}`,
    'an address in a style': svg('<rect width="5" height="5" style="fill:url(http://x.test/)"/>'), cdata: svg(`${p}<![CDATA[x]]>`),
    'not closed': svg('<g>'), 'two roots': doc + doc, 'said twice': svg('<rect width="5" width="6" height="5"/>'),
    'too deep': svg('<g>'.repeat(SVG_LIMITS.depth + 1) + p + '</g>'.repeat(SVG_LIMITS.depth + 1)), 'too many shapes': svg(p.repeat(SVG_LIMITS.shapes + 1)),
    'too many marks': svg('<g/>'.repeat(SVG_LIMITS.marks + 1)), 'too many corners': svg(`<polygon points="${'1,1 2,2 '.repeat(3000)}"/>`),
    'too long': svg(p + ' '.repeat(SVG_LIMITS.text)), 'numbers past any size': svg('<rect width="1e300" height="5"/>'),
  })) assert.ok(reason(text), name);
  // Long hostile text is answered in good time.
  const began = Date.now();
  for (const text of [`<svg ${'a '.repeat(500000)}`, svg(`<g transform="${'translate(1)'.repeat(300000)}"/>`), svg(`<path d="${'M0 0'.repeat(400000)}"/>`), `<!DOCTYPE svg ${' '.repeat(1000000)}`, `${'<g>'.repeat(1000000)}`]) assert.ok(reason(text));
  assert.ok(Date.now() - began < 8000, `${Date.now() - began} ms`);
});

test('an outline keeps the corners and ends the file gives it, through the painter and through the Layers panel', async () => {
  const read = readSvg(svg('<polyline points="10,10 50,10 50,50" fill="none" stroke="#000" stroke-width="4" stroke-linecap="square"/><polygon points="60,60 90,60 90,90" stroke="#000" stroke-width="2" stroke-linejoin="bevel"/>', 'width="100" height="100"'));
  const layers = svgLayers(read, { width: 100, height: 100 });
  const seen = layers.map((layer) => {
    const ctx = new Proxy({ globalAlpha: 1, lineJoin: 'miter', miterLimit: 10, lineCap: 'butt' }, { get: (o, k) => (k in o ? o[k] : () => ({ addColorStop() {}, width: 0 })), set: (o, k, v) => { o[k] = v; return true; } });
    const plan = { W: 100, H: 100, duration: 5, fps: 30, theme: { bg: '#000', text: '#fff', dim: '#aaa', accent: '#ffc107' }, layers: [], images: [], videos: {}, assets: {}, context: {}, opts: { background: 'transparent' } };
    applyLayerPatches(plan, [{ id: 's', ...layer }]);
    paintFrame(ctx, plan, 0);
    return [ctx.lineJoin, ctx.miterLimit, ctx.lineCap];
  });
  assert.deepEqual(seen, [['miter', 4, 'square'], ['bevel', 10, 'butt']]);
  const { shapeOutline, outlineStroke } = await import('../apps/desktop/renderer/apps/image/geometry.js');
  const changed = outlineStroke({ ...shapeOutline(layers[0].stroke, 100), colour: '#ff0000' }, 100);
  assert.deepEqual([changed.color, changed.join, changed.miter, changed.cap], ['#ff0000', 'miter', 4, 'square']);
  assert.equal('ends' in shapeOutline({ color: '#000000', width: 0.01 }, 100), false);
});

test('a sharp corner near the edge is let in when its point stays inside, and refused when it does not', () => {
  // A right angle reaches 1.41 of half the width, not the four a miter limit allows.
  const at = (points) => svgLayers(readSvg(svg(`<polygon points="${points}" fill="none" stroke="#000" stroke-width="4"/>`, 'width="100" height="100"')), { width: 400, height: 400 }, { x: 100, y: 100, width: 100, height: 100 });
  assert.equal(at('3,3 97,3 97,97 3,97')?.length, 1);
  assert.equal(at('5,50 60,20 60,80')?.length, 1);
  // A thinner corner in the same place: its point reaches past the file's own edge.
  assert.equal(at('5,50 95,24.2 95,75.8'), null);
});
