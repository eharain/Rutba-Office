// The Layers panel (I7): the stack top first, a group's layers under it; an
// eye to show or hide, a padlock to lock, a name renamed by a double-click,
// a row dragged up or down the list (or into a group) to reorder; under the
// list, the chosen layer's opacity, blend mode and what its kind has to set
// (its words, its look, its colour, a chart's numbers, an adjustment's
// strength). Everything it changes goes to the window as a change to the
// project, so undo and save see it the same way as anything else.

import React, { useEffect, useRef, useState } from 'react';
import { Button, Icon, Select, t } from '@rutba/office-ui';
import { layerRows, isGroup, isLocked, BLEND_MODES } from '@rutba/studio/layers';
import { hasCorners } from '@rutba/studio/shape-path';
import { ADJUST_PRESETS, WORDART_PRESETS, GEOMETRIES, ICON_NAMES, CHART_KINDS } from '@rutba/studio/host';
import { dataToText, textToData } from '@rutba/studio/chart-data';
import { nameOf, BLEND_NAMES, ADJUST_NAMES, WORDART_NAMES, SHAPE_NAMES, ICON_NAMES_SHOWN, CHART_NAMES } from './words.js';
import { DASHES, shapeOutline, outlineStroke, plainColour } from './geometry.js';

const LINE_NAMES = { solid: t('slides.solid'), dash: t('word.ribbon.dashed'), dot: t('word.ribbon.dotted'), dashdot: t('image.dash-and-dot') };

const TYPE_ICON = { image: 'picture', textblock: 'mkText', text: 'mkText', wordart: 'wordArt', shape: 'shape', icon: 'star', chart: 'chart', adjust: 'sliders', group: 'folder' };
const COLOURS = ['#ffffff', '#111111', '#e0393e', '#f5d90a', '#2e9e4f', '#2f7de1', '#7b49d6'];

/** The adjustment sliders an adjustment layer shows: [key, label, min, max, step]. */
const ADJUST_SLIDERS = [
  ['exposure', t('common.exposure'), -2, 2, 0.05],
  ['brightness', t('image.brightness'), -1, 1, 0.02],
  ['contrast', t('image.contrast'), -1, 1, 0.02],
  ['saturation', t('image.saturation'), -1, 1, 0.02],
  ['vibrance', t('image.layers-panel.vibrance'), -1, 1, 0.02],
  ['temperature', t('image.temperature'), -1, 1, 0.02],
  ['tint', t('image.tint'), -1, 1, 0.02],
  ['vignette', t('image.vignette'), -1, 1, 0.02],
  ['sharpen', t('image.sharpen'), 0, 1, 0.02],
];

/** The colour a layer is painted in, where it has one to choose. */
function colourOf(p) {
  if (p.type === 'wordart') return p.style?.fill?.color || WORDART_PRESETS[p.preset]?.style?.fill?.color || '#ffffff';
  return p.fill?.color || p.color || '#ffffff';
}
function colourChange(p, c) {
  if (p.type === 'wordart') return { style: { fill: { kind: 'solid', color: c } } };
  return { fill: { kind: 'solid', color: c } };
}

export function LayersPanel({ doc, selected, onSelect, onChange, onDrop, onStep, onGroup, onUngroup, onDuplicate, onRemove, assets, target = null, onTarget = null, onMask = null, hasSelection = false, canApplyMask = null, keepsSelection = null, onLoadSelection = null, scopedId = null, cornersOf = null, onCorners = null }) {
  const rows = layerRows(doc);
  const [collapsed, setCollapsed] = useState(() => new Set());
  const [renaming, setRenaming] = useState(null);
  const [drag, setDrag] = useState(null);
  const listRef = useRef(null);
  const primary = selected[selected.length - 1] || null;
  const layer = primary ? doc.patches.find((p) => p.id === primary) : null;
  const shown = rows.filter((r) => !(r.parent && collapsed.has(r.parent)));

  // A row held and moved more than a few pixels is being dragged: where it
  // would land is worked out from the pointer over the rows.
  const startDrag = (e, id) => {
    if (e.button !== 0 || e.target.closest('button, input')) return;
    const y0 = e.clientY;
    let moving = false;
    const where = (ev) => {
      const items = [...(listRef.current?.querySelectorAll('.im-layer') || [])];
      for (const el of items) {
        const r = el.getBoundingClientRect();
        if (ev.clientY < r.top || ev.clientY > r.bottom) continue;
        const f = (ev.clientY - r.top) / r.height;
        const target = el.dataset.layer;
        const group = el.dataset.group === '1';
        return { target, where: group && f > 0.3 && f < 0.7 ? 'into' : f < 0.5 ? 'above' : 'below' };
      }
      const last = items[items.length - 1];
      if (last && ev.clientY > last.getBoundingClientRect().bottom) return { target: last.dataset.layer, where: 'below' };
      return null;
    };
    const move = (ev) => {
      if (!moving && Math.abs(ev.clientY - y0) < 4) return;
      moving = true;
      const at = where(ev);
      setDrag(at && at.target !== id ? { id, ...at } : { id });
    };
    const up = (ev) => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      if (moving) {
        const at = where(ev);
        if (at && at.target !== id) onDrop(id, at.target, at.where);
      }
      setDrag(null);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
  };

  const pick = (e, id) => {
    if (e.ctrlKey || e.metaKey) onSelect(selected.includes(id) ? selected.filter((x) => x !== id) : [...selected, id]);
    else if (e.shiftKey && primary) {
      const ids = shown.map((r) => r.id);
      const a = ids.indexOf(primary);
      const b = ids.indexOf(id);
      onSelect(ids.slice(Math.min(a, b), Math.max(a, b) + 1));
    } else onSelect([id]);
  };

  return (
    <div className="im-layers" data-role="layers">
      <div className="im-layer-list" ref={listRef} role="listbox" aria-label={t('common.layers')} aria-multiselectable="true">
        {shown.map((r) => {
          const p = r.patch;
          const hidden = p.visible === false;
          const on = selected.includes(r.id);
          const mark = drag && drag.target === r.id ? drag.where : null;
          return (
            <div
              key={r.id}
              className={`im-layer${on ? ' on' : ''}${hidden ? ' hidden' : ''}${r.depth ? ' deep' : ''}${mark ? ` drop-${mark}` : ''}${drag?.id === r.id ? ' lifted' : ''}`}
              data-layer={r.id}
              data-type={p.type}
              data-group={r.group ? '1' : '0'}
              role="option"
              aria-selected={on}
              onMouseDown={(e) => { startDrag(e, r.id); }}
              onClick={(e) => pick(e, r.id)}
            >
              {r.group ? (
                <button
                  type="button"
                  className="im-layer-fold"
                  aria-label={collapsed.has(r.id) ? t('image.layers-panel.show-its-layers') : t('image.layers-panel.hide-its-layers')}
                  onClick={(e) => { e.stopPropagation(); setCollapsed((s) => { const n = new Set(s); if (n.has(r.id)) n.delete(r.id); else n.add(r.id); return n; }); }}
                >
                  <Icon name={collapsed.has(r.id) ? 'chevronRight' : 'chevronDown'} size={12} />
                </button>
              ) : null}
              <button
                type="button"
                className="im-layer-eye"
                data-role="eye"
                aria-pressed={!hidden}
                data-tip={hidden ? t('image.layers-panel.show-the-layer') : t('image.layers-panel.hide-the-layer')}
                onClick={(e) => { e.stopPropagation(); onChange(r.id, { visible: hidden }); }}
              >
                <Icon name={hidden ? 'eyeOff' : 'eye'} size={14} />
              </button>
              <span className={`im-layer-thumbs${target?.id === r.id ? ` target-${target.part}` : ''}`}>
                <span className="im-thumb-hit pixels" data-role="target-pixels" onClick={(e) => { if (onTarget && !r.group) { e.stopPropagation(); onSelect([r.id]); onTarget(r.id, 'pixels'); } }}>
                  <Thumb patch={p} assets={assets} />
                </span>
                {p.paintMask ? (
                  <span className="im-thumb-hit mask" data-role="target-mask" data-tip={t('image.layers-panel.layers-mask-white')} onClick={(e) => { e.stopPropagation(); onSelect([r.id]); onTarget?.(r.id, 'mask'); }}>
                    <MaskThumb mask={p.paintMask} asset={assets?.[p.paintMask.url]} />
                  </span>
                ) : null}
              </span>
              {renaming === r.id ? (
                <input
                  className="im-layer-rename"
                  defaultValue={nameOf(p)}
                  autoFocus
                  onClick={(e) => e.stopPropagation()}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') e.currentTarget.blur();
                    if (e.key === 'Escape') { e.currentTarget.value = nameOf(p); e.currentTarget.blur(); }
                    e.stopPropagation();
                  }}
                  onBlur={(e) => {
                    const v = e.currentTarget.value.trim();
                    if (v && v !== nameOf(p)) onChange(r.id, { label: v });
                    setRenaming(null);
                  }}
                />
              ) : (
                <span className="im-layer-name" onDoubleClick={(e) => { e.stopPropagation(); setRenaming(r.id); }}>{nameOf(p)}</span>
              )}
              {p.opacity != null && p.opacity < 1 ? <span className="im-layer-meta">{`${Math.round(p.opacity * 100)}%`}</span> : null}
              <button
                type="button"
                className={`im-layer-lock${p.locked ? ' on' : ''}`}
                data-role="lock"
                aria-pressed={Boolean(p.locked)}
                data-tip={p.locked ? t('image.layers-panel.unlock-the-layer') : t('image.layers-panel.lock-the-layer')}
                onClick={(e) => { e.stopPropagation(); onChange(r.id, { locked: !p.locked }); }}
              >
                <Icon name={p.locked ? 'lock' : 'unlock'} size={13} />
              </button>
            </div>
          );
        })}
      </div>
      <div className="im-layer-tools">
        <Button icon="layerUp" title={t('image.layers-panel.bring-forward-one')} disabled={!primary} onClick={() => onStep(primary, +1)} data-role="layer-up" />
        <Button icon="layerDown" title={t('image.layers-panel.send-backward-one')} disabled={!primary} onClick={() => onStep(primary, -1)} data-role="layer-down" />
        <Button icon="groupObj" title={t('image.group-chosen-layers')} disabled={!selected.length} onClick={() => onGroup(selected)} data-role="layer-group" />
        <Button icon="ungroupObj" title={t('image.layers-panel.ungroup-layers-come')} disabled={!layer || !isGroup(layer)} onClick={() => onUngroup(primary)} data-role="layer-ungroup" />
        <Button icon="duplicate" title={t('image.layers-panel.duplicate-the-layer')} disabled={!primary} onClick={() => onDuplicate(primary)} data-role="layer-duplicate" />
        <Button icon="trash" title={t('image.delete-the-layer')} disabled={!selected.length} onClick={() => onRemove(selected)} data-role="layer-delete" />
      </div>
      {layer ? <LayerProperties layer={layer} size={doc.size} cornersOn={cornersOf === layer.id} onCorners={onCorners && !isLocked(doc, layer.id) ? onCorners : null} onChange={onChange} onMask={onMask} canvasWidth={doc.size?.width || 1} hasSelection={hasSelection} canApplyMask={canApplyMask ? canApplyMask(layer) : false} keepsSelection={keepsSelection ? keepsSelection(layer) : false} selectionLoaded={hasSelection && scopedId === layer.id} onLoadSelection={onLoadSelection} /> : <div className="rw-hint im-layer-hint">{t('image.layers-panel.choose-layer-set')}</div>}
    </div>
  );
}

function Thumb({ patch, assets }) {
  const ref = useRef(null);
  const asset = patch.type === 'image' ? assets?.[patch.url] : null;
  const version = asset?.version || 0;
  useEffect(() => {
    const c = ref.current;
    if (!c || !asset?.img) return;
    const ctx = c.getContext('2d');
    ctx.clearRect(0, 0, c.width, c.height);
    const k = Math.min(c.width / asset.width, c.height / asset.height);
    const w = asset.width * k;
    const h = asset.height * k;
    ctx.drawImage(asset.img, (c.width - w) / 2, (c.height - h) / 2, w, h);
  }, [asset, version, patch.rev]);
  if (asset?.img) return <canvas ref={ref} className="im-layer-thumb pic" width={36} height={26} />;
  if (patch.type === 'shape') return <span className="im-layer-thumb" data-chip="1"><span className="im-layer-block" style={{ background: plainColour(colourOf(patch), colourOf(patch)) }} /></span>;
  const swatch = patch.type === 'icon' || patch.type === 'wordart' || patch.type === 'textblock' ? plainColour(colourOf(patch), colourOf(patch)) : null;
  return (
    <span className="im-layer-thumb" style={swatch ? { '--chip': swatch } : undefined} data-chip={swatch ? '1' : '0'}>
      <Icon name={TYPE_ICON[patch.type] || 'layers'} size={14} />
    </span>
  );
}

/** A layer's painted mask, small: white where it shows the layer, black where it hides it. */
function MaskThumb({ mask, asset }) {
  const ref = useRef(null);
  const version = asset?.version || 0;
  useEffect(() => {
    const c = ref.current;
    if (!c) return;
    const g = c.getContext('2d');
    g.setTransform(1, 0, 0, 1, 0, 0);
    g.globalCompositeOperation = 'source-over';
    g.fillStyle = mask.outside === 0 ? '#000000' : '#ffffff';
    g.fillRect(0, 0, c.width, c.height);
    if (asset?.img) {
      const x = (mask.fx ?? 0) * c.width;
      const y = (mask.fy ?? 0) * c.height;
      const w = (mask.fw ?? 1) * c.width;
      const h = (mask.fh ?? 1) * c.height;
      g.fillStyle = '#000000';
      g.fillRect(x, y, w, h);
      g.drawImage(asset.img, x, y, w, h);
    }
    if (mask.invert) {
      g.globalCompositeOperation = 'difference';
      g.fillStyle = '#ffffff';
      g.fillRect(0, 0, c.width, c.height);
    }
  }, [asset, version, mask.fx, mask.fy, mask.fw, mask.fh, mask.invert, mask.outside, mask.rev]);
  return <canvas ref={ref} className={`im-layer-thumb mask${mask.off ? ' off' : ''}`} width={36} height={26} data-mask-off={mask.off ? '1' : '0'} />;
}

/** The chosen layer's mask: add one, or set its feather, turn it over, turn it off, apply it, delete it. */
function MaskProperties({ layer, onMask, canvasWidth, hasSelection, canApply }) {
  const m = layer.paintMask;
  if (!m) {
    return (
      <div className="im-mask-add" data-role="mask-add">
        <div className="im-props-sub"><Icon name="mask" size={13} /><span>{t('image.layers-panel.add-a-mask')}</span></div>
        <span className="im-mask-kinds">
          <Button label={t('image.layers-panel.reveal-all')} title={t('image.layers-panel.reveal-all-white')} onClick={() => onMask(layer.id, 'add', 'reveal')} data-role="mask-reveal" />
          <Button label={t('common.hide-all')} title={t('image.layers-panel.hide-all-black')} onClick={() => onMask(layer.id, 'add', 'hide')} data-role="mask-hide" />
          <Button label={t('image.layers-panel.from')} title={t('image.layers-panel.selection-layer-shows')} disabled={!hasSelection} onClick={() => onMask(layer.id, 'add', 'selection')} data-role="mask-selection" />
        </span>
      </div>
    );
  }
  const px = Math.round((m.feather || 0) * canvasWidth);
  return (
    <div className="im-mask-props" data-role="mask-props">
      <div className="im-props-sub"><Icon name="mask" size={13} /><span>{t('image.layers-panel.mask')}</span></div>
      <label className="im-prop" data-prop="feather">
        <span className="im-prop-label">{t('image.feather')}</span>
        <span className="im-prop-range">
          <input type="range" min={0} max={120} value={px} data-role="mask-feather" onChange={(e) => onMask(layer.id, 'feather', Number(e.target.value) / canvasWidth)} />
          <span className="im-ps-value">{`${px} ${t('common.px')}`}</span>
        </span>
      </label>
      <div className="im-mask-checks">
        <label className="im-check"><input type="checkbox" checked={Boolean(m.invert)} data-role="mask-invert" onChange={(e) => onMask(layer.id, 'invert', e.target.checked)} /><span>{t('image.invert')}</span></label>
        <label className="im-check"><input type="checkbox" checked={Boolean(m.off)} data-role="mask-off" onChange={(e) => onMask(layer.id, 'off', e.target.checked)} /><span>{t('common.turn-off')}</span></label>
      </div>
      <div className="im-mask-actions">
        <Button label={t('common.apply')} title={t('image.layers-panel.apply-mask-made')} disabled={!canApply} onClick={() => onMask(layer.id, 'apply')} data-role="mask-apply" />
        <Button icon="trash" label={t('common.delete')} title={t('image.layers-panel.delete-mask-whole')} onClick={() => onMask(layer.id, 'remove')} data-role="mask-delete" />
      </div>
    </div>
  );
}

/** The chosen layer's own settings. */
function LayerProperties({ layer, onChange, onMask = null, canvasWidth = 1, hasSelection = false, canApplyMask = false, keepsSelection = false, selectionLoaded = false, onLoadSelection = null, size = null, cornersOn = false, onCorners = null }) {
  const id = layer.id;
  const group = isGroup(layer);
  const opacity = Math.round((layer.opacity == null ? 1 : layer.opacity) * 100);
  const [chartText, setChartText] = useState(() => (layer.type === 'chart' ? dataToText(layer) : ''));
  useEffect(() => { if (layer.type === 'chart') setChartText(dataToText(layer)); }, [id]); // eslint-disable-line react-hooks/exhaustive-deps

  const row = (label, control, role) => (
    <label className="im-prop" data-prop={role}>
      <span className="im-prop-label">{label}</span>
      {control}
    </label>
  );
  const colours = (
    <div className="im-prop-colours" data-prop="colour">
      {COLOURS.map((c) => (
        <button key={c} type="button" className="im-swatch small" style={{ background: c }} aria-pressed={colourOf(layer).toLowerCase() === c} aria-label={c} data-swatch={c} onClick={() => onChange(id, colourChange(layer, c), t('common.colour'))} />
      ))}
      <label className="im-swatch small more" data-tip={t('image.more-colours')}>
        <input type="color" value={plainColour(colourOf(layer))} onChange={(e) => onChange(id, colourChange(layer, e.target.value), t('common.colour'))} aria-label={t('image.more-colours')} />
      </label>
    </div>
  );

  return (
    <div className="im-props" data-props={layer.type}>
      <div className="im-props-head">{nameOf(layer)}</div>
      {layer.quick ? <div className="rw-hint" data-role="adjusted-note">{t('image.layers-panel.adjust-filters-tabs')}</div> : null}
      {layer.quick && keepsSelection && onLoadSelection ? (
        <div className="im-scope-row">
          <Button icon="marquee" label={selectionLoaded ? t('image.layers-panel.selection') : t('image.layers-panel.load')} title={t('image.layers-panel.load-selection-selection')} disabled={selectionLoaded} onClick={() => onLoadSelection(id)} data-role="load-selection" />
        </div>
      ) : null}
      {row(t('common.opacity'), (
        <span className="im-prop-range">
          <input type="range" min={0} max={100} value={opacity} data-role="opacity" onChange={(e) => onChange(id, { opacity: Number(e.target.value) / 100 }, t('common.opacity'), 'opacity')} />
          <span className="im-ps-value">{`${opacity}%`}</span>
        </span>
      ), 'opacity')}
      {!group ? row(t('common.blend'), (
        <Select value={layer.blend || 'normal'} data-role="blend" onChange={(e) => onChange(id, { blend: e.target.value }, t('common.blend'))}>
          {BLEND_MODES.map((m) => <option key={m} value={m}>{BLEND_NAMES[m] || m}</option>)}
        </Select>
      ), 'blend') : null}
      {layer.type === 'textblock' || layer.type === 'text' || layer.type === 'wordart' ? (
        <>
          {row(t('common.words'), (
            <textarea className="rw-input im-prop-text" rows={3} value={layer.text || ''} data-role="layer-text" onChange={(e) => onChange(id, { text: e.target.value }, t('common.words'), 'text')} />
          ), 'text')}
          {layer.type === 'wordart' ? row(t('common.style'), (
            <Select value={layer.preset || 'plain'} data-role="wordart-preset" onChange={(e) => onChange(id, { preset: e.target.value, style: undefined }, t('common.style'))}>
              {Object.keys(WORDART_PRESETS).map((k) => <option key={k} value={k}>{WORDART_NAMES[k] || k}</option>)}
            </Select>
          ), 'preset') : null}
          {layer.type === 'textblock' ? row(t('common.align'), (
            <span className="im-prop-seg">
              {[['left', 'alignLeft', t('common.align-left-2')], ['center', 'alignCenter', t('common.centre')], ['right', 'alignRight', t('common.align-right-2')]].map(([v, icon, tip]) => (
                <Button key={v} icon={icon} title={tip} pressed={(layer.align || 'left') === v} onClick={() => onChange(id, { align: v }, t('common.align'))} />
              ))}
            </span>
          ), 'align') : null}
          {row(t('common.colour'), colours, 'colour')}
        </>
      ) : null}
      {layer.type === 'shape' ? (
        <>
          {row(t('common.shape'), (
            <Select value={layer.geometry || 'rect'} data-role="geometry" onChange={(e) => onChange(id, { geometry: e.target.value }, t('common.shape'))}>
              {layer.rings ? <option value="freeform">{SHAPE_NAMES.freeform}</option> : null}
              {GEOMETRIES.map((g) => <option key={g} value={g}>{SHAPE_NAMES[g] || g}</option>)}
            </Select>
          ), 'geometry')}
          {size && hasCorners(layer, size) ? (
            <>
              <Button icon="polygon" label={t('image.corners.edit-corners')} pressed={cornersOn} disabled={!onCorners} data-role="edit-corners" onClick={() => onCorners?.(cornersOn ? null : id)} />
              {cornersOn ? <div className="rw-hint" role="status">{t('image.corners.how')}</div> : null}
            </>
          ) : null}
          {row(t('common.fill'), colours, 'colour')}
          {(layer.geometry || 'rect') === 'rect' ? row(t('image.layers-panel.corners'), (
            <span className="im-prop-range">
              <input type="range" min={0} max={50} value={Math.round((layer.radius || 0) * 100)} data-role="shape-radius" data-tip={t('image.layers-panel.how-round-corners')} onChange={(e) => onChange(id, { radius: Number(e.target.value) / 100 }, t('image.layers-panel.corners'), 'radius')} />
              <span className="im-ps-value">{`${Math.round((layer.radius || 0) * 100)}%`}</span>
            </span>
          ), 'radius') : null}
          {(() => {
            const o = shapeOutline(layer.stroke, canvasWidth);
            const set = (change) => onChange(id, { stroke: outlineStroke({ ...o, on: true, ...change }, canvasWidth) }, t('common.outline'), change.px != null ? 'outline-width' : undefined);
            return row(t('common.outline'), (
              <span className="im-prop-outline">
                <input type="checkbox" checked={o.on} data-role="shape-outline" aria-label={t('common.outline')} onChange={(e) => onChange(id, { stroke: outlineStroke({ ...o, on: e.target.checked }, canvasWidth) }, t('common.outline'))} />
                <input type="color" value={plainColour(o.colour, '#111111')} disabled={!o.on} data-role="shape-outline-colour" aria-label={t('image.outline-colour')} onChange={(e) => set({ colour: e.target.value })} />
                <input type="number" className="rw-input im-prop-num" min={1} max={200} value={o.px} disabled={!o.on} data-role="shape-outline-width" aria-label={t('image.layers-panel.outline-width-pixels')} onChange={(e) => { const v = Number(e.target.value); if (v > 0) set({ px: v }); }} />
                <Select value={o.dash} disabled={!o.on} data-role="shape-outline-dash" aria-label={t('image.layers-panel.line-type')} onChange={(e) => set({ dash: e.target.value })}>
                  {DASHES.map((d) => <option key={d} value={d}>{LINE_NAMES[d]}</option>)}
                </Select>
              </span>
            ), 'outline');
          })()}
        </>
      ) : null}
      {layer.type === 'icon' ? (
        <>
          {row(t('common.icon'), (
            <Select value={layer.name || 'star'} data-role="icon-name" onChange={(e) => onChange(id, { name: e.target.value }, t('common.icon'))}>
              {ICON_NAMES.map((n) => <option key={n} value={n}>{ICON_NAMES_SHOWN[n] || n}</option>)}
            </Select>
          ), 'icon')}
          {row(t('common.colour'), colours, 'colour')}
        </>
      ) : null}
      {layer.type === 'chart' ? (
        <>
          {row(t('common.chart'), (
            <Select value={layer.chart || 'bar'} data-role="chart-kind" onChange={(e) => onChange(id, { chart: e.target.value }, t('common.chart'))}>
              {CHART_KINDS.map((k) => <option key={k} value={k}>{CHART_NAMES[k] || k}</option>)}
            </Select>
          ), 'chart')}
          {row(t('image.layers-panel.numbers'), (
            <textarea
              className="rw-input im-prop-text"
              rows={5}
              value={chartText}
              data-role="chart-data"
              onChange={(e) => { setChartText(e.target.value); onChange(id, textToData(e.target.value), t('image.layers-panel.numbers'), 'chart-data'); }}
            />
          ), 'data')}
          <div className="rw-hint">{t('image.layers-panel.one-name-one')}</div>
        </>
      ) : null}
      {layer.type === 'adjust' ? (
        <>
          {row(t('image.layers-panel.look'), (
            <Select value={layer.preset || 'none'} data-role="adjust-preset" onChange={(e) => onChange(id, { preset: e.target.value, adjust: undefined }, t('image.layers-panel.look'))}>
              {Object.keys(ADJUST_PRESETS).map((k) => <option key={k} value={k}>{ADJUST_NAMES[k] || k}</option>)}
            </Select>
          ), 'preset')}
          {ADJUST_SLIDERS.map(([key, label, min, max, step]) => {
            const base = ADJUST_PRESETS[layer.preset]?.adjust?.[key] ?? 0;
            const v = layer.adjust?.[key] ?? base;
            return (
              <label key={key} className="im-ps" data-adjust={key}>
                <span className="im-ps-label">{label}</span>
                <input type="range" min={min} max={max} step={step} value={v} onChange={(e) => onChange(id, { adjust: { ...(layer.adjust || {}), [key]: Number(e.target.value) } }, label, `adjust-${key}`)} onDoubleClick={() => onChange(id, { adjust: { ...(layer.adjust || {}), [key]: base } }, label)} />
                <span className="im-ps-value">{Number(v).toFixed(2)}</span>
              </label>
            );
          })}
          <div className="rw-hint">{t('image.layers-panel.adjustment-changes-every')}</div>
        </>
      ) : null}
      {!group && onMask ? <MaskProperties layer={layer} onMask={onMask} canvasWidth={canvasWidth} hasSelection={hasSelection} canApply={canApplyMask} /> : null}
    </div>
  );
}

export const LAYERS_CSS = `
.im-side-tabs { display: flex; gap: 2px; padding: 8px 10px 6px; border-bottom: 1px solid var(--line-soft); }
.im-side-tabs button { flex: 1; border: 0; background: none; font: inherit; font-size: 12px; font-weight: 600; color: var(--ink-2); padding: 5px 8px; border-radius: var(--r-1); cursor: pointer; }
.im-side-tabs button:hover { background: var(--hover); color: var(--ink); }
.im-side-tabs button[aria-selected='true'] { background: var(--selected); color: var(--accent-text); }
.im-layers { display: flex; flex-direction: column; padding: 8px 10px 16px; gap: 8px; }
.im-layer-list { display: flex; flex-direction: column; border: 1px solid var(--line); border-radius: var(--r-2); background: var(--surface); overflow: hidden; min-height: 40px; }
.im-layer { position: relative; display: flex; align-items: center; gap: 6px; height: 36px; padding: 0 6px; border-bottom: 1px solid var(--line-soft); cursor: default; user-select: none; font-size: 12px; color: var(--ink); }
.im-layer:last-child { border-bottom: 0; }
.im-layer:hover { background: var(--hover); }
.im-layer.on { background: var(--selected); }
.im-layer.deep { padding-inline-start: 22px; }
.im-layer.hidden .im-layer-name, .im-layer.hidden .im-layer-thumb { opacity: 0.45; }
.im-layer.lifted { opacity: 0.55; }
.im-layer.drop-above::before, .im-layer.drop-below::after { content: ''; position: absolute; inset-inline: 4px; height: 2px; background: var(--accent); border-radius: 1px; z-index: 2; }
.im-layer.drop-above::before { top: -1px; }
.im-layer.drop-below::after { bottom: -1px; }
.im-layer.drop-into { box-shadow: inset 0 0 0 2px var(--accent); }
.im-layer-eye, .im-layer-lock, .im-layer-fold { flex: none; width: 22px; height: 22px; display: grid; place-items: center; border: 0; background: none; color: var(--ink-2); border-radius: var(--r-1); cursor: pointer; padding: 0; }
.im-layer-eye:hover, .im-layer-lock:hover, .im-layer-fold:hover { background: var(--hover); color: var(--ink); }
.im-layer-fold { width: 16px; margin-inline-end: -4px; }
.im-layer-lock { color: var(--ink-3); opacity: 0; }
.im-layer:hover .im-layer-lock, .im-layer-lock.on { opacity: 1; }
.im-layer-lock.on { color: var(--ink-2); }
.im-layer-thumb { flex: none; width: 36px; height: 26px; border-radius: 3px; display: grid; place-items: center; color: var(--ink-2);
  background: repeating-conic-gradient(#e9e9ec 0% 25%, #ffffff 0% 50%) 50% / 8px 8px; border: 1px solid var(--line); }
.im-layer-thumb[data-chip='1'] { color: var(--chip); background: #3b3f47; }
.im-layer-thumb.pic { padding: 0; }
.im-layer-block { width: 18px; height: 13px; border-radius: 2px; box-shadow: inset 0 0 0 1px rgba(255,255,255,0.35); }
.im-layer-name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.im-layer[data-type='group'] .im-layer-name { font-weight: 600; }
.im-layer-meta { color: var(--ink-3); font-size: 11px; font-variant-numeric: tabular-nums; }
.im-layer-rename { flex: 1; min-width: 0; font: inherit; font-size: 12px; padding: 2px 4px; border: 1px solid var(--accent); border-radius: 3px; background: var(--surface); color: var(--ink); }
.im-layer-tools { display: flex; gap: 2px; justify-content: space-between; }
.im-layer-tools .rw-btn.icon { width: 30px; height: 26px; }
.im-layer-hint { padding: 4px 2px; }
.im-props { display: flex; flex-direction: column; gap: 9px; padding-top: 10px; border-top: 1px solid var(--line-soft); }
.im-props-head { font-size: 12px; font-weight: 600; color: var(--ink); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.im-scope-row { display: flex; gap: 6px; margin-top: -2px; }
.im-scope-row .rw-btn { height: 26px; padding: 0 10px; font-size: 11.5px; border: 1px solid var(--line); background: var(--surface); gap: 6px; }
.im-scope-row .rw-btn:hover:not(:disabled) { border-color: var(--accent); }
.im-prop { display: grid; grid-template-columns: 64px 1fr; align-items: center; gap: 8px; font-size: 12px; }
.im-prop-label { color: var(--ink-2); }
.im-prop .rw-select { width: 100%; min-width: 0; }
.im-prop-range { display: grid; grid-template-columns: 1fr 36px; align-items: center; gap: 6px; }
.im-prop-outline { display: flex; align-items: center; gap: 6px; }
.im-prop-outline input[type="color"] { width: 28px; height: 22px; padding: 0; border: 1px solid var(--line); border-radius: 4px; background: none; }
.im-prop-num { width: 56px; }
.im-prop-range input[type=range] { -webkit-appearance: none; appearance: none; width: 100%; height: 16px; margin: 0; background: transparent; }
.im-prop-range input[type=range]::-webkit-slider-runnable-track { height: 3px; border-radius: 2px; background: var(--line); }
.im-prop-range input[type=range]::-webkit-slider-thumb { -webkit-appearance: none; width: 13px; height: 13px; margin-top: -5px; border-radius: 50%; background: var(--bg, #fff); border: 2px solid var(--accent); }
.im-prop-text { width: 100%; box-sizing: border-box; resize: vertical; font: inherit; font-size: 12px; min-height: 52px; line-height: 1.4; }
.im-prop-colours { display: flex; flex-wrap: wrap; gap: 4px; }
.im-swatch.small { width: 18px; height: 18px; }
.im-prop-seg { display: flex; gap: 2px; }
.im-prop-seg .rw-btn.icon { width: 28px; height: 24px; }
.im-layer-thumbs { display: inline-flex; gap: 3px; flex: none; margin-inline-end: 2px; }
.im-thumb-hit { display: inline-flex; border-radius: 4px; outline: 2px solid transparent; outline-offset: 1px; cursor: pointer; }
.im-layer-thumbs.target-pixels .im-thumb-hit.pixels, .im-layer-thumbs.target-mask .im-thumb-hit.mask { outline-color: var(--accent); }
.im-layer-thumb.mask { background: #000; }
.im-layer-thumb.mask.off { opacity: 0.45; box-shadow: inset 0 0 0 1px #d23c3c; }
.im-mask-add { display: flex; flex-direction: column; gap: 7px; padding-top: 8px; border-top: 1px solid var(--line-soft); font-size: 12px; }
.im-mask-kinds { display: grid; grid-template-columns: 1fr 1fr 1.4fr; gap: 4px; }
.im-mask-kinds .rw-btn, .im-mask-actions .rw-btn { height: 26px; padding: 0 8px; font-size: 11.5px; border: 1px solid var(--line); background: var(--surface); justify-content: center; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.im-mask-kinds .rw-btn:hover:not(:disabled), .im-mask-actions .rw-btn:hover:not(:disabled) { border-color: var(--accent); }
.im-mask-kinds .rw-btn { padding: 0 4px; }
.im-mask-props { display: flex; flex-direction: column; gap: 8px; padding-top: 8px; border-top: 1px solid var(--line-soft); }
.im-props-sub { display: flex; align-items: center; gap: 6px; font-size: 12px; font-weight: 600; color: var(--ink); }
.im-mask-checks { display: flex; gap: 16px; padding-inline-start: 72px; }
.im-mask-actions { display: flex; gap: 6px; padding-inline-start: 72px; }
`;
