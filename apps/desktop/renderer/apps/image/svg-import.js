// An SVG file opened or put in as shapes (S91). The file is read by the
// studio's own strict reader, which answers with shapes only when they would
// look the same as the drawing; anything else stays what it was before, a
// picture. The file's own code, addresses and styles are never run or fetched.

import React, { useState } from 'react';
import { Dialog, Button, t } from '@rutba/office-ui';
import { readSvg, svgLayers } from '@rutba/studio/svg-read';
import { nextId } from '@rutba/studio/doc';
import { emptyImage } from '@rutba/studio/layers';

/** An SVG's shapes, or null when it holds anything that is not one. */
export function svgShapes(text) {
  const read = readSvg(text);
  return read.reason || !read.marks.length ? null : read;
}

/** The shapes as layers of a picture `size` big (inside `box` of it, when given), or null when they would not look the same there. */
export function shapesAt(read, size, box = null) {
  if (!read || !(size?.width >= 1) || !(size?.height >= 1)) return null;
  const made = svgLayers(read, size, box);
  return made?.length ? made : null;
}

/** `doc` with the shapes on top, each with an id of its own, and those ids. */
export function withShapes(doc, shapes) {
  let next = doc;
  const ids = [];
  for (const patch of shapes) {
    const id = nextId(next, 'shape');
    ids.push(id);
    next = { ...next, patches: [...next.patches, { ...patch, id }] };
  }
  return { doc: next, ids };
}

/** A new picture `size` big holding the shapes. */
export const pictureOfShapes = (shapes, size) => withShapes(emptyImage(size), shapes).doc;

/** Where a drawing goes in a picture: its middle, at its own size or as much of it as fits. */
export function placeIn(own, size) {
  const k = Math.min(1, (size.width * 0.8) / own.width, (size.height * 0.8) / own.height);
  const width = own.width * k;
  const height = own.height * k;
  return { x: (size.width - width) / 2, y: (size.height - height) / 2, width, height };
}

/** The tick that keeps the shapes. It cannot be ticked where they would not look the same. */
export function KeepShapes({ can, keep, onKeep }) {
  return (
    <label className="im-check">
      <input type="checkbox" checked={can && keep} disabled={!can} onChange={(e) => onKeep(e.target.checked)} data-role="svg-keep" />
      <span>{t('image.svg-import.keep-shapes')}</span>
    </label>
  );
}

/** Asked when an SVG of shapes goes into a picture: answers true (shapes), false (a picture) or null (nothing). */
export function SvgInsertDialog({ onDone }) {
  const [keep, setKeep] = useState(true);
  return (
    <Dialog
      title={t('common.insert-a-picture')}
      width={360}
      onClose={() => onDone(null)}
      actions={
        <>
          <Button label={t('common.cancel')} onClick={() => onDone(null)} />
          <Button primary label={t('common.insert')} onClick={() => onDone(keep)} data-role="svg-insert" />
        </>
      }
    >
      <KeepShapes can keep={keep} onKeep={setKeep} />
    </Dialog>
  );
}
