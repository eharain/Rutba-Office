// Shapes saved as SVG (S91): every ready-made shape and a drawn polygon go in
// as shapes, with their fill, outline, turn and opacity; what SVG would show
// differently is handed back to go in as a picture, and no visible layer is
// ever missing from the plan; names are escaped, and nothing outside the file
// is ever pointed at.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { FREEFORM, boxRings } from '../packages/studio/src/freeform.js';
import { GEOMETRIES } from '../packages/studio/src/toolset.js';
import { applyLayerPatches } from '../packages/studio/src/index.js';
import { pictureReason, shapeElement, shapeExtent, svgParts, writeSvg, xmlText } from '../packages/studio/src/svg-write.js';
import { readColour } from '../packages/studio/src/svg-colour.js';
import { recordShape } from '../packages/studio/src/shape-path.js';

const SIZE = { width: 1000, height: 500 };
const plan = (...layers) => ({ W: SIZE.width, H: SIZE.height, layers: layers.map((l, i) => ({ z: i, visible: true, ...l })), opts: {} });
const shape = (more = {}) => ({ id: 's', type: 'shape', geometry: 'rect', fx: 0.5, fy: 0.5, fw: 0.2, fh: 0.2, fill: { kind: 'solid', color: '#ff0000' }, ...more });
const kinds = (parts) => parts.map((p) => (p.kind === 'shape' ? p.layer.id : `[${p.ids.join(' ')}]`)).join(' ');

test('S91: every ready-made shape goes into an SVG as a shape', () => {
  for (const geometry of GEOMETRIES) {
    const layer = shape({ geometry, rot: 15, stroke: { color: '#000000', width: 0.01 } });
    const p = plan(layer);
    assert.equal(pictureReason(p.layers[0], p), null, `${geometry} should stay a shape`);
    const el = shapeElement(p.layers[0], SIZE);
    assert.match(el, /^<(rect|ellipse|polygon|path) /, geometry);
    assert.doesNotMatch(el, /NaN|undefined|null|Infinity/, geometry);
    assert.match(el, /transform="translate\(500 250\) rotate\(15\)"/, geometry);
  }
});

test('S91: a drawn polygon keeps its corners, its holes and whether it is open', () => {
  const own = (rings, more) => shapeElement({ ...shape(), geometry: FREEFORM, ...boxRings(rings, SIZE), ...more }, SIZE);
  assert.match(own([[[100, 50], [300, 80], [200, 250]]]), /^<polygon points="100,50 300,80 200,250" fill="#ff0000"/);
  assert.match(own([[[100, 50], [300, 80], [200, 250]]], { open: true, fill: null }), /^<polyline points="100,50 300,80 200,250" fill="none"/);
  const hole = own([[[0, 0], [400, 0], [400, 400], [0, 400]], [[100, 100], [200, 100], [200, 200]]], { rule: 'evenodd' });
  assert.match(hole, /^<path d="M0 0L400 0L400 400L0 400ZM100 100L200 100L200 200Z" fill-rule="evenodd"/);
});

test('S91: fill, outline, dashes, opacity, turn and lean are all written', () => {
  const el = shapeElement(shape({ opacity: 0.5, fill: { kind: 'solid', color: 'rgba(0, 0, 255, 0.5)' }, stroke: { color: '#00ff00', width: 0.01, dash: [0.02, 0.01] } }), SIZE);
  assert.equal(el, '<rect x="400" y="200" width="200" height="100" fill="#0000ff" fill-opacity="0.25" stroke="#00ff00" stroke-opacity="0.5" stroke-width="10" stroke-linejoin="round" stroke-dasharray="20 10"></rect>');
  assert.match(shapeElement(shape({ skewX: 20 }), SIZE), /transform="matrix\(1 0 -0\.36397023 1 500 250\)"/);
  const defs = [];
  assert.match(shapeElement(shape({ opacity: 0.5, fill: { kind: 'linear', angle: 0, stops: [[1, '#0000ff80'], [0, '#ff0000']] } }), SIZE, defs), /fill="url\(#fill-1\)" fill-opacity="0\.5"/);
  assert.equal(defs[0], '<linearGradient id="fill-1" gradientUnits="userSpaceOnUse" x1="400" y1="250" x2="600" y2="250"><stop offset="0" stop-color="#ff0000"/><stop offset="1" stop-color="#0000ff" stop-opacity="0.502"/></linearGradient>');
  shapeElement(shape({ fill: { kind: 'radial', stops: [[0, '#ffffff'], [1, '#000000']] } }), SIZE, defs);
  assert.match(defs[1], /^<radialGradient id="fill-2" .*cx="500" cy="250" r="100"><stop offset="0\.05"/);
});

test('S91: what SVG would show differently goes in as a picture, in its own place', () => {
  const why = (more) => { const p = plan(shape(more)); return pictureReason(p.layers[0], p); };
  assert.equal(why({ shadow: { blur: 4 } }), 'shadow');
  assert.equal(why({ mask: { kind: 'ellipse' } }), 'mask');
  assert.equal(why({ paintMask: { url: 'x' } }), 'mask');
  assert.equal(why({ paintMask: { url: 'x', off: true } }), null);
  assert.equal(why({ filter: { blur: 3 } }), 'effect');
  assert.equal(why({ blend: 'multiply' }), 'blend');
  assert.equal(why({ fill: { kind: 'solid', color: 'color-mix(in srgb, red, blue)' } }), 'colour');
  assert.equal(why({ fw: 0 }), 'size');
  const text = { id: 't', type: 'textblock' };
  const photo = { id: 'p', type: 'image' };
  assert.equal(kinds(svgParts(plan(photo, shape({ id: 'a' }), text, { ...text, id: 'u' }, shape({ id: 'b' })))), '[p] a [t u] b');
});

test('S91: a blend or an adjustment turns everything it changes into one picture, and no visible layer is left out', () => {
  const adjust = { id: 'fx', type: 'adjust' };
  const parts = svgParts(plan(shape({ id: 'a' }), adjust, shape({ id: 'b' })));
  assert.equal(kinds(parts), '[a fx] b');
  assert.equal(parts[0].ground, true, 'the canvas colour is in the picture the adjustment changes');
  assert.equal(kinds(svgParts(plan(shape({ id: 'a' }), shape({ id: 'b', blend: 'screen' }), shape({ id: 'c' })))), '[a b] c');
  // Put on one layer, it goes with that layer and the others stay shapes.
  assert.equal(kinds(svgParts(plan(shape({ id: 'a' }), shape({ id: 'b' }), { ...adjust, on: 'b' }, shape({ id: 'c' })))), 'a [b fx] c');
  const every = plan(shape({ id: 'a' }), { id: 'p', type: 'image' }, shape({ id: 'h', visible: false }), { id: 'new-kind', type: 'something-new' }, shape({ id: 'z', shadow: {} }));
  const ids = svgParts(every).flatMap((p) => (p.kind === 'shape' ? [p.layer.id] : p.ids)).sort();
  assert.deepEqual(ids, ['a', 'new-kind', 'p', 'z'], 'all but the hidden one');
});

test('S91: one shape alone, cut to what it covers, its blend set aside', () => {
  const p = plan({ id: 'p', type: 'image' }, shape({ id: 'a', blend: 'multiply', stroke: { color: '#000000', width: 0.02 } }));
  const parts = svgParts(p, { only: 'a' });
  assert.equal(kinds(parts), 'a');
  assert.deepEqual(shapeExtent(parts[0].layer, SIZE), { x: 390, y: 190, w: 220, h: 120 });
  const turned = shapeExtent(shape({ rot: 90 }), SIZE);
  assert.ok(0.001 > Math.abs(turned.w - 100) && 0.001 > Math.abs(turned.h - 200), 'the turn is counted');
  assert.match(writeSvg(p, parts, { view: shapeExtent(parts[0].layer, SIZE) }), /width="220" height="120" viewBox="390 190 220 120"/);
});

test('S91: names are escaped, and nothing but a PNG inside the file is ever pointed at', () => {
  assert.equal(xmlText(`a<b> & "c" 'd'\u0000\u000b\ud800!`), 'a&lt;b&gt; &amp; &quot;c&quot; &#39;d&#39;!');
  assert.equal(xmlText('شکل 😀'), 'شکل 😀');
  const nasty = '</title><script>alert(1)</script>';
  const text = writeSvg(plan(), [{ kind: 'shape', layer: shape({ name: nasty }) }]);
  assert.doesNotMatch(text, /<script/);
  assert.match(text, /<title>&lt;\/title&gt;&lt;script&gt;/);
  const picture = (href) => writeSvg(plan(), [{ kind: 'picture', ids: ['p'], x: 1, y: 2, w: 3, h: 4, href }]);
  assert.match(picture('data:image/png;base64,AAAA'), /<image x="1" y="2" width="3" height="4" preserveAspectRatio="none" xlink:href="data:image\/png;base64,AAAA"\/>/);
  for (const bad of ['https://example.com/a.png', 'file:///c:/a.png', 'data:image/svg+xml;base64,AAAA', 'data:image/png;base64,AA"/><script>']) assert.throws(() => picture(bad), /in the file itself/, bad);
  // A colour that is not one could close the mark it is written in: it never reaches the file.
  assert.equal(readColour('red"/><script>'), null);
  assert.equal(pictureReason(shape({ stroke: { width: 0.01, color: '"/><script>' } }), plan()), 'colour');
});

test('B262: no line joins one outline of a shape to the next, in the picture or in its SVG', () => {
  let more = 0;
  for (const geometry of GEOMETRIES) {
    const { steps } = recordShape({ geometry }, 200, 100);
    steps.forEach(([name, cx, cy, rx, ry, turn, from], i) => {
      if (name !== 'ellipse' || i === 0) return;
      more += 1;
      // A canvas draws a line from where the pen is to where an ellipse starts, so the pen is lifted to there first; a slice's side is meant.
      const start = geometry === 'pie' ? [cx, cy] : [cx + rx * Math.cos(from), cy + ry * Math.sin(from)];
      assert.deepEqual(steps[i - 1], ['moveTo', ...start], geometry);
    });
  }
  assert.equal(more, 4, 'the ring, the tag, the gear and the slice');
  for (const geometry of ['ring', 'tag', 'gear']) {
    const d = / d="([^"]+)"/.exec(shapeElement(shape({ geometry, fill: null, stroke: { color: '#000000', width: 0.01 } }), SIZE))[1];
    assert.match(d.slice(1), /M[-\d. ]+A/, `${geometry}: the second outline starts on its own`);
    assert.doesNotMatch(d, /[ZM][-\d. ]*L[-\d. ]+A/, geometry);
  }
});

test('S91: colours as people write them', () => {
  assert.deepEqual(readColour('#F00'), { hex: '#ff0000', alpha: 1 });
  assert.equal(readColour('rebeccapurple').hex, '#663399');
  assert.equal(readColour('transparent').alpha, 0);
  assert.deepEqual(readColour('rgb(1, 2, 3)'), { hex: '#010203', alpha: 1 });
  for (const no of ['', null, undefined, 'url(#a)', 'currentColor', 'rgb(1,2)', '#12', 'hsl(0,1%,1%)', 'constructor']) assert.equal(readColour(no), null, String(no));
});

test('S91: the compiled layer the writer is given is the one the painter draws', () => {
  // A shape compiled with no fill named gets the painter's own.
  const p = { ...plan(), duration: 5, fps: 30, theme: { bg: '#000', text: '#fff', dim: '#aaa', accent: '#ffc107' }, images: [], videos: {}, assets: {}, context: {} };
  applyLayerPatches(p, [{ id: 's', type: 'shape', geometry: 'star', fx: 0.5, fy: 0.5, fw: 0.2, fh: 0.2, shadow: false }]);
  const [layer] = p.layers;
  assert.equal(pictureReason(layer, plan()), null);
  assert.match(shapeElement(layer, SIZE), /^<polygon points="[^"]+" fill="#[0-9a-f]{6}"/);
});

test('S91: Image offers SVG, asks before it saves one, and says what becomes of each layer', () => {
  const read = (f) => readFileSync(new URL(`../apps/desktop/renderer/apps/${f}`, import.meta.url), 'utf8');
  assert.match(read('image/formats.js'), /\['svg', 'SVG'\]/);
  const dialog = read('image/svg-export.js');
  for (const key of ['stay-shapes', 'as-picture', 'left-out']) assert.ok(dialog.includes(`image.svg-export.${key}`), key);
  assert.match(read('image.js'), /if \(!svg\.alone\) setKept\(exported\)/, 'one shape alone is not the picture kept');
});
