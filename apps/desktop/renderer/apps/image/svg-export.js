// The picture saved as an SVG file (S91). Polygons and the ready-made shapes
// go in as shapes another program can edit; whatever SVG would show
// differently (a photo, words in a font, a shadow, an effect) is drawn and goes
// in as a picture in its own place among them. The file is made while the
// dialog is open, so what the dialog says of each layer is what the file holds.

import React, { useEffect, useRef, useState } from 'react';
import { Dialog, Button, t, msg } from '@rutba/office-ui';
import { svgParts, shapeExtent, pictureReason, writeSvg } from '@rutba/studio/svg-write';
import { isGroup } from '@rutba/studio/layers';
import { planAt, renderLayered, pngBytes } from './layered.js';
import { nameOf } from './words.js';

/** What the Export tab needs to know of a format the picture encoders do not write. */
export const SVG_FORMAT = { mime: 'image/svg+xml', ext: 'svg', quality: false };

function base64(bytes) {
  let out = '';
  // By runs whose length divides by three, so the pieces join into one address.
  for (let i = 0; i < bytes.length; i += 24573) out += btoa(String.fromCharCode(...bytes.subarray(i, i + 24573)));
  return out;
}

/** The part of a canvas with anything on it, or null when it is all clear. */
function inkOf(canvas) {
  const { width: w, height: h } = canvas;
  const { data } = canvas.getContext('2d').getImageData(0, 0, w, h);
  const row = (y) => { for (let i = y * w * 4 + 3, end = i + w * 4; i < end; i += 4) if (data[i]) return true; return false; };
  let top = 0;
  while (top < h && !row(top)) top += 1;
  if (top === h) return null;
  let bottom = h - 1;
  while (!row(bottom)) bottom -= 1;
  let left = w;
  let right = -1;
  for (let y = top; y <= bottom; y++) {
    const at = y * w * 4 + 3;
    for (let x = 0; x < left; x++) if (data[at + x * 4]) { left = x; break; }
    for (let x = w - 1; x > right; x--) if (data[at + x * 4]) { right = x; break; }
  }
  return { x: left, y: top, w: right - left + 1, h: bottom - top + 1 };
}

/** A canvas as a picture part of the file, cut to what is on it; null when nothing is. */
async function pictureOf(canvas) {
  const ink = inkOf(canvas);
  if (!ink) return null;
  let cut = canvas;
  if (ink.w !== canvas.width || ink.h !== canvas.height) {
    cut = document.createElement('canvas');
    cut.width = ink.w;
    cut.height = ink.h;
    cut.getContext('2d').drawImage(canvas, -ink.x, -ink.y);
  }
  return { kind: 'picture', ...ink, href: `data:image/png;base64,${base64(await pngBytes(cut))}` };
}

/** A plan whose layers carry the names the Layers panel shows. */
function namedPlan(doc, assets) {
  const plan = planAt(doc, assets, 1);
  const names = new Map(doc.patches.map((p) => [p.id, nameOf(p)]));
  for (const layer of plan.layers) layer.name = names.get(layer.id) ?? layer.name;
  return plan;
}

/** Whether the chosen layer can be a file of its own: a shape SVG can hold, and on show. */
export function svgAlone(doc, assets, id) {
  if (doc?.patches.find((p) => p.id === id)?.type !== 'shape') return false;
  const plan = namedPlan(doc, assets);
  const layer = plan.layers.find((l) => l.id === id && l.visible !== false);
  return Boolean(layer) && !pictureReason(layer, plan, { alone: true });
}

/**
 * The SVG file of a layered picture, or of the one shape `only`:
 * `{ text, width, height, shapes, pictures, left }`, the last three the names
 * of the layers that stay shapes, go in as a picture, and have nothing to show.
 */
export async function svgOfLayers(doc, assets, only = null) {
  const plan = namedPlan(doc, assets);
  const name = (id) => nameOf(doc.patches.find((p) => p.id === id));
  const planned = svgParts(plan, { only });
  const parts = [];
  const shapes = [];
  const pictures = [];
  const inFile = new Set();
  let ground = only ? null : plan.opts.background;
  for (const part of planned) {
    if (part.kind === 'shape') {
      parts.push(part);
      shapes.push(name(part.layer.id));
      inFile.add(part.layer.id);
      continue;
    }
    const wanted = new Set(part.ids);
    const alone = {
      ...doc,
      options: part.ground ? doc.options : { ...doc.options, background: 'transparent' },
      patches: doc.patches.map((p) => (isGroup(p) || wanted.has(p.id) ? p : { ...p, visible: false })),
    };
    // The canvas's own colour is in a picture of everything beneath a blend.
    if (part.ground) ground = null;
    const made = await pictureOf(renderLayered(alone, assets, 1));
    if (!made) continue;
    parts.push(made);
    for (const id of part.ids) { pictures.push(name(id)); inFile.add(id); }
  }
  const left = only ? [] : doc.patches.filter((p) => !isGroup(p) && !inFile.has(p.id)).map(nameOf);
  const view = only && planned[0] ? shapeExtent(planned[0].layer, { width: plan.W, height: plan.H }) : null;
  const text = writeSvg(plan, parts, { view, ground });
  return { text, width: Math.round(view ? view.w : plan.W), height: Math.round(view ? view.h : plan.H), shapes, pictures, left };
}

/** The SVG file of a picture with no layers: that picture, whole. */
export async function svgOfPicture(canvas) {
  const made = await pictureOf(canvas);
  const plan = { W: canvas.width, H: canvas.height, layers: [], opts: {} };
  return { text: writeSvg(plan, made ? [made] : []), width: canvas.width, height: canvas.height, shapes: [], pictures: [t('common.picture')], left: [] };
}

/**
 * Asked before an SVG is saved: the whole picture or the chosen shape alone,
 * and what happens to each layer. `make(only)` answers the file.
 */
export function SvgExportDialog({ make, chosen = null, onSave, onClose }) {
  const [alone, setAlone] = useState(false);
  const [made, setMade] = useState(null);
  const [error, setError] = useState('');
  const makeRef = useRef(make);
  useEffect(() => {
    let on = true;
    setMade(null);
    setError('');
    makeRef.current(alone && chosen ? chosen.id : null).then((r) => { if (on) setMade(r); }, (err) => { if (on) setError(err.message); });
    return () => { on = false; };
  }, [alone, chosen?.id]); // eslint-disable-line react-hooks/exhaustive-deps
  const line = (role, key, names) => (names?.length ? <div data-role={role}>{t(key, { names: names.join(', ') })}</div> : null);
  return (
    <Dialog
      title={t('common.export-as-format', { format: 'SVG' })}
      width={440}
      onClose={onClose}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={onClose} />
          <Button primary label={t('common.export-2')} disabled={!made} onClick={() => onSave({ ...made, alone })} data-role="svg-save" />
        </>
      }
    >
      <div className="im-svg-out" aria-live="polite" aria-busy={!made && !error}>
        {chosen ? (
          <div className="im-resize-by" role="radiogroup" aria-label={t('common.export-as-format', { format: 'SVG' })}>
            <label><input type="radio" name="svg-what" checked={!alone} onChange={() => setAlone(false)} data-role="svg-whole" /> {t('image.svg-export.whole')}</label>
            <label><input type="radio" name="svg-what" checked={alone} onChange={() => setAlone(true)} data-role="svg-alone" /> {t('video.inspector.only-name', { name: chosen.name })}</label>
          </div>
        ) : null}
        {line('svg-shapes', msg('image.svg-export.stay-shapes'), made?.shapes)}
        {line('svg-pictures', msg('image.svg-export.as-picture'), made?.pictures)}
        {line('svg-left', msg('image.svg-export.left-out'), made?.left)}
        {error ? <div role="alert">{error}</div> : null}
        <div className="rw-hint">{t('image.formats.svg-keeps-shapes')}</div>
      </div>
    </Dialog>
  );
}

export const SVG_EXPORT_CSS = `
.im-svg-out { display: flex; flex-direction: column; gap: 10px; font-size: 12.5px; line-height: 1.45; min-height: 90px; overflow-wrap: anywhere; }
`;
