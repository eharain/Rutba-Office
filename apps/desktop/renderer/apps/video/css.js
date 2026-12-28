// The Video window's look. The monitor and the timeline are dark in either
// theme, as an editor's are: pictures are judged against black, and a
// clip's colours read on a dark track. The ribbon and the properties pane
// follow the suite's theme.

export const CSS = `
.vd-editor { flex: 1; min-height: 0; display: flex; flex-direction: column; background: #121418; }
.vd-top { flex: 1; min-height: 0; display: flex; }
.vd-monitor { flex: 1; min-width: 0; display: flex; flex-direction: column; background: #0b0c0f; }
.vd-stage { flex: 1; min-height: 0; display: grid; place-items: center; position: relative; overflow: hidden;
  background: radial-gradient(ellipse at center, #16181d 0%, #0b0c0f 70%); }
.vd-stage .rw-empty { color: rgba(255,255,255,0.78); }
.vd-stage .rw-empty h2, .vd-stage .rw-empty h3, .vd-stage .rw-empty .rw-empty-title { color: #fff; }
.vd-stage .vd-start-record, .vd-stage .vd-start-voice { color: #e6e8ee; border-color: rgba(255,255,255,0.22); background: rgba(255,255,255,0.06); }
.vd-stage .vd-start-record:hover:not(:disabled), .vd-stage .vd-start-voice:hover:not(:disabled) { background: rgba(255,255,255,0.12); }
.vd-frame { position: relative; box-shadow: 0 0 0 1px rgba(255,255,255,0.08), 0 12px 40px rgba(0,0,0,0.55); background: #000; }
.vd-canvas { width: 100%; height: 100%; display: block; cursor: default; }
.vd-outline { position: absolute; box-sizing: border-box; border: 1.5px solid #ffd54a; box-shadow: 0 0 0 1px rgba(0,0,0,0.6); pointer-events: none; border-radius: 2px; transform-origin: 50% 50%; }
.vd-picked { position: absolute; inset: 0; pointer-events: none; }
.vd-qr-empty { position: absolute; box-sizing: border-box; display: grid; place-items: center; padding: 4px; border: 1.5px dashed rgba(255,255,255,0.8); border-radius: 4px; background: rgba(0,0,0,0.5); color: #fff; font-size: 12px; line-height: 1.25; text-align: center; overflow: hidden; pointer-events: none; }
.vd-stalk { position: absolute; left: 0; top: 0; overflow: visible; pointer-events: none; }
.vd-stalk line { stroke: #ffd54a; stroke-width: 1.5; }
.vd-grip { position: absolute; width: 11px; height: 11px; margin: -6px 0 0 -6px; box-sizing: border-box; background: #fff; border: 1.5px solid #ffd54a; border-radius: 2px; box-shadow: 0 0 0 1px rgba(0,0,0,0.5); pointer-events: none; }
.vd-grip.g-rotate { width: 13px; height: 13px; margin: -7px 0 0 -7px; border-radius: 50%; background: #ffd54a; border-color: #fff; }
.vd-export-canvas { position: fixed; left: -10000px; top: 0; width: 16px; height: 9px; pointer-events: none; }

.vd-transport { display: flex; align-items: center; gap: 4px; padding: 6px 12px; background: #15171c; border-top: 1px solid #23262d; color: #d9dce3; }
.vd-transport .rw-btn { color: #cfd3db; }
.vd-transport .rw-btn:hover:not(:disabled) { background: rgba(255,255,255,0.08); }
.vd-transport .vd-play { width: 34px; height: 34px; border-radius: 50%; background: var(--accent-fill); color: #fff; margin: 0 4px; }
.vd-transport .vd-play:hover:not(:disabled) { background: color-mix(in srgb, var(--accent) 85%, #fff); }
.vd-time { font-size: 12px; font-variant-numeric: tabular-nums; min-width: 58px; text-align: center; color: #f1f3f7; font-weight: 600; }
.vd-time.total { color: #8b919c; font-weight: 500; }
.vd-scrub { flex: 1; accent-color: var(--accent); min-width: 80px; }
.vd-scrub-wrap { position: relative; flex: 1; display: flex; align-items: center; min-width: 80px; }
.vd-scrub-wrap .vd-scrub { width: 100%; margin: 0; }
.vd-scrub-range { position: absolute; inset: 0; pointer-events: none; }
.vd-scrub-band { position: absolute; top: 50%; height: 6px; margin-top: -3px; background: rgba(255, 213, 74, 0.35); border-radius: 3px; }
.vd-scrub-edge { position: absolute; top: 50%; width: 10px; height: 18px; margin: -9px 0 0 -5px; background: #ffd54a; pointer-events: auto; cursor: ew-resize; box-shadow: 0 0 0 1px rgba(0,0,0,0.5); }
.vd-scrub-edge.e-in { clip-path: polygon(0 0, 100% 0, 100% 35%, 45% 50%, 45% 100%, 0 100%); }
.vd-scrub-edge.e-out { clip-path: polygon(0 0, 100% 0, 100% 100%, 55% 100%, 55% 50%, 0 35%); }
.vd-range-edge { position: absolute; top: 0; bottom: 0; width: 11px; margin-left: -5px; z-index: 2; cursor: ew-resize; background: #ffd54a; }
.vd-range-edge.e-in { clip-path: polygon(40% 0, 100% 0, 100% 45%, 55% 60%, 55% 100%, 40% 100%); }
.vd-range-edge.e-out { clip-path: polygon(0 0, 60% 0, 60% 100%, 45% 100%, 45% 60%, 0 45%); }

.vd-split { height: 6px; flex: none; cursor: row-resize; background: #0e1013; border-top: 1px solid #23262d; border-bottom: 1px solid #23262d; }
.vd-split:hover { background: #1c1f26; }
/* Its grip, so it reads as something to take hold of. */
.vd-split { display: grid; place-items: center; outline: none; }
.vd-split::after { content: ''; width: 36px; height: 2px; border-radius: 1px; background: #3a3f49; }
.vd-split:hover::after, .vd-split:focus-visible::after { background: var(--accent); }
.vd-split:focus-visible { background: #1c1f26; }
/* Time runs left to right in every language, as it does in every editor; the words in it follow the window. */
.vd-timeline { flex: none; display: flex; min-height: 0; background: #17191e; direction: ltr; }
.vd-transport { direction: ltr; }
.vd-tl-scroll { flex: 1; overflow: auto; position: relative; min-height: 0; }
.vd-tl-scroll::-webkit-scrollbar { height: 11px; width: 11px; }
.vd-tl-scroll::-webkit-scrollbar-thumb { background: #3a3f49; border-radius: 6px; border: 2px solid #17191e; }
.vd-tl-scroll::-webkit-scrollbar-track { background: #17191e; }
.vd-tl-inner { position: relative; }

.vd-ruler { position: sticky; top: 0; z-index: 6; display: flex; height: 28px; background: #1d2026; border-bottom: 1px solid #2c3038; }
.vd-ruler-corner { position: sticky; left: 0; z-index: 7; width: 120px; flex: none; background: #1d2026; border-right: 1px solid #2c3038; display: flex; align-items: center; justify-content: center; }
.vd-ruler-time { font-size: 12px; font-weight: 700; color: #ffd54a; font-variant-numeric: tabular-nums; }
.vd-ruler-track { position: relative; height: 100%; cursor: ew-resize; }
.vd-tick { position: absolute; top: 0; bottom: 0; border-left: 1px solid #4a505b; }
.vd-tick span { position: absolute; left: 4px; top: 3px; font-size: 10px; color: #9aa1ad; white-space: nowrap; font-variant-numeric: tabular-nums; }
.vd-tick.minor { top: 19px; border-left-color: #353a43; }
.vd-range { position: absolute; top: 0; bottom: 0; background: rgba(255, 213, 74, 0.16); border-left: 2px solid #ffd54a; border-right: 2px solid #ffd54a; }
.vd-marker { position: absolute; bottom: 1px; width: 10px; height: 12px; margin-left: -5px; padding: 0; border: 0; background: #4fc3f7; clip-path: polygon(0 0, 100% 0, 100% 62%, 50% 100%, 0 62%); cursor: grab; z-index: 1; }
.vd-playhead-cap { position: absolute; bottom: 0; width: 13px; height: 13px; margin-left: -6px; background: #ff4d5e; clip-path: polygon(0 0, 100% 0, 100% 50%, 50% 100%, 0 50%); pointer-events: none; }
.vd-playhead { position: absolute; top: 14px; width: 2px; margin-left: -1px; background: #ff4d5e; pointer-events: none; z-index: 5; box-shadow: 0 0 6px rgba(255,77,94,0.5); }
.vd-snapline { position: absolute; top: 0; width: 1px; background: #ffd54a; pointer-events: none; z-index: 5; }

.vd-row { display: flex; border-bottom: 1px solid #23262d; }
.vd-row.first-sound { border-top: 2px solid #2f343d; }
.vd-row-head { position: sticky; left: 0; z-index: 4; flex: none; display: flex; align-items: center; gap: 2px; padding: 0 6px 0 10px; background: #1d2026; border-right: 1px solid #2c3038; color: #c8ccd4; }
.vd-row.pic .vd-row-head { box-shadow: inset 3px 0 0 #5b8def; }
.vd-row.snd .vd-row-head { box-shadow: inset 3px 0 0 #2fbf8a; }
.vd-row-name { font-size: 11.5px; font-weight: 700; letter-spacing: 0.02em; flex: 1; }
/* The grips: the track names' column wider at the ruler's corner, each kind of track taller at the foot of its name. */
.vd-head-grip { position: absolute; top: 0; bottom: 0; right: -3px; width: 6px; cursor: col-resize; z-index: 8; }
.vd-lane-grip { position: absolute; left: 0; right: 0; bottom: -3px; height: 6px; cursor: row-resize; z-index: 5; }
.vd-head-grip:hover, .vd-lane-grip:hover { background: color-mix(in srgb, var(--accent) 60%, transparent); }
.vd-row-btn { width: 24px; height: 22px; border: 0; border-radius: 5px; background: transparent; color: #8b919c; display: grid; place-items: center; position: relative; cursor: pointer; }
.vd-row-btn:hover { background: rgba(255,255,255,0.08); color: #e6e9ef; }
.vd-row-btn.on { color: #ffd54a; }
.vd-slash { position: absolute; width: 16px; height: 1.5px; background: #ffd54a; transform: rotate(-45deg); }
.vd-row-track { position: relative; background: #1a1c21; }
.vd-row.pic .vd-row-track { background: repeating-linear-gradient(90deg, #1a1c21 0, #1a1c21 59px, #1c1e24 59px, #1c1e24 60px); }
.vd-row.empty .vd-row-track { background: #16181c; }
.vd-row-track.dim .vd-clip { opacity: 0.4; }

.vd-clip { position: absolute; top: 3px; border-radius: 6px; overflow: hidden; cursor: grab; box-sizing: border-box;
  border: 1px solid rgba(255,255,255,0.14); box-shadow: 0 1px 2px rgba(0,0,0,0.4); user-select: none; touch-action: none; }
.vd-clip:active { cursor: grabbing; }
.vd-clip.k-video { background: #2c3a5a; }
.vd-clip.k-image { background: #3d3360; }
.vd-clip.k-sound { background: #1a4a3c; border-color: rgba(120, 230, 190, 0.25); }
.vd-clip.k-text { background: linear-gradient(180deg, #7b4bd1, #5f37a8); }
.vd-clip.k-shape { background: linear-gradient(180deg, #b7792a, #8c5b1d); }
.vd-clip.k-icon { background: linear-gradient(180deg, #8a4fb8, #66398a); }
.vd-clip.k-highlight { background: linear-gradient(180deg, #c9a227, #94761a); }
/* The starters in one row under the empty preview's words, centred on them however wide the row is. */
.vd-starters { display: flex; flex-wrap: nowrap; align-items: center; justify-content: center; gap: 6px; margin-top: 16px; width: max-content; max-width: 92vw; position: relative; left: 50%; transform: translateX(-50%); }
.vd-starters-head { font-size: 12px; color: rgba(255,255,255,0.62); margin-inline-end: 4px; white-space: nowrap; }
.vd-starter { display: inline-flex; align-items: center; gap: 6px; padding: 6px 11px; border-radius: 8px; border: 1px solid rgba(255,255,255,0.16); background: rgba(255,255,255,0.06); color: #eef0f4; font: inherit; font-size: 12.5px; white-space: nowrap; cursor: pointer; }
.vd-starter:hover { background: rgba(255,255,255,0.12); border-color: rgba(255,255,255,0.3); }
.vd-clip.k-wordart { background: linear-gradient(180deg, #c2477a, #93305a); }
/* The library's other layers: words in a box and a chart, and what lies over the whole frame. */
.vd-clip.k-textblock { background: linear-gradient(180deg, #6a55c9, #4d3d9c); }
.vd-clip.k-chart { background: linear-gradient(180deg, #2f8f8a, #216864); }
.vd-clip.k-qr { background: linear-gradient(180deg, #5c6675, #414957); }
.vd-clip.k-adjust, .vd-clip.k-gradient, .vd-clip.k-progress, .vd-clip.k-edges, .vd-clip.k-outro { background: linear-gradient(180deg, #55606f, #3b4350); border-style: dashed; }
.vd-clip.k-textblock .vd-clip-label, .vd-clip.k-chart .vd-clip-label, .vd-clip.k-qr .vd-clip-label, .vd-clip.k-adjust .vd-clip-label, .vd-clip.k-gradient .vd-clip-label, .vd-clip.k-progress .vd-clip-label, .vd-clip.k-edges .vd-clip-label, .vd-clip.k-outro .vd-clip-label { top: 0; bottom: 0; background: none; }
.vd-zoom-row { display: flex; align-items: center; gap: 6px; margin: 4px 0; }
.vd-zoom-row .rw-select { flex: 1; min-width: 0; padding: 3px 6px; }
.vd-zoom-len { font-size: 11px; color: var(--ink-2); white-space: nowrap; }
.vd-zoom-on, .vd-zoom-off { margin-top: 6px; }
.vd-export-dialog .rw-dialog-body { display: flex; flex-direction: column; gap: 14px; }
.vd-export-section { display: flex; flex-direction: column; gap: 6px; }
.vd-export-label { font-size: 11.5px; font-weight: 600; color: var(--ink-2); }
.vd-export-cards { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 6px; }
.vd-export-card { display: flex; flex-direction: column; gap: 2px; min-height: 44px; padding: 8px 11px; border: 1px solid var(--line); border-radius: 8px; background: var(--surface); color: var(--ink); font: inherit; text-align: start; cursor: pointer; }
.vd-export-card:hover { background: var(--hover); }
.vd-export-card:focus-visible { outline: 2px solid var(--accent); outline-offset: 1px; }
.vd-export-card[aria-checked="true"] { border-color: var(--accent); background: var(--selected); box-shadow: inset 0 0 0 1px var(--accent); }
.vd-export-card-top { display: flex; align-items: baseline; justify-content: space-between; gap: 8px; }
.vd-export-card-name { font-size: 13px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; min-width: 0; }
.vd-export-card-size { flex: none; font-size: 12px; color: var(--ink-2); font-variant-numeric: tabular-nums; }
.vd-export-card-detail { display: block; font-size: 11.5px; color: var(--ink-3); line-height: 1.35; }
.vd-export-new { display: inline-block; margin-inline-start: 6px; padding: 0 5px; border-radius: 3px; background: color-mix(in srgb, var(--good) 16%, transparent); color: var(--good); font-size: 10px; font-style: normal; font-weight: 700; vertical-align: 1px; }
.vd-export-fit { display: flex; flex-direction: column; gap: 8px; padding: 12px; border: 1px solid var(--line); border-radius: 10px; background: var(--surface-2); }
.vd-export-fit-on { display: flex; align-items: center; gap: 8px; font-size: 13px; font-weight: 600; cursor: pointer; }
.vd-export-chips { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
.vd-export-chip { height: 30px; padding: 0 12px; border-radius: 15px; border: 1px solid var(--line); background: var(--surface); color: var(--ink); font: inherit; font-size: 12.5px; cursor: pointer; }
.vd-export-chip:hover { background: var(--hover); }
.vd-export-chip:focus-visible { outline: 2px solid var(--accent); outline-offset: 1px; }
.vd-export-chip[aria-pressed="true"] { border-color: var(--accent); background: var(--selected); font-weight: 600; }
.vd-export-typed { display: inline-flex; align-items: center; gap: 6px; font-size: 12.5px; color: var(--ink-2); }
.vd-export-typed .rw-input { width: 70px; }
.vd-export-cover .vd-export-chips { gap: 12px; }
.vd-mark-row { display: flex; flex-wrap: wrap; gap: 6px; margin: 6px 0 2px; }
.vd-export-cover-kind { width: auto; }
.vd-export-aim { font-size: 12.5px; color: var(--ink-2); line-height: 1.5; }
.vd-export-too-low { display: flex; align-items: flex-start; gap: 8px; padding: 8px 10px; border-radius: 8px; background: color-mix(in srgb, var(--warn) 14%, transparent); color: var(--ink); font-size: 12.5px; line-height: 1.45; }
.vd-export-too-low svg { flex: none; margin-top: 1px; color: var(--warn); }
.vd-export-link { padding: 0; border: 0; background: none; color: inherit; font: inherit; font-weight: 600; text-decoration: underline; cursor: pointer; }
.vd-export-warn { font-size: 12px; color: var(--bad, #c62828); }
.vd-export-stopped { display: flex; flex-direction: column; gap: 4px; padding: 8px 10px; border: 1px solid var(--line); border-radius: 6px; }
.vd-export-fresh { display: flex; align-items: center; gap: 6px; font-size: 12px; }
.vd-export-several { margin: 0 0 2px; }
.vd-voice-track { display: flex; gap: 6px; align-items: center; min-width: 0; }
.vd-voice-name { min-width: 0; flex: 1; }
.vd-export-cut-list { list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 6px; }
.vd-export-cut { display: grid; grid-template-columns: minmax(0, 1.1fr) minmax(0, 1fr) minmax(0, 1.4fr) minmax(0, 1.3fr) auto auto; gap: 6px; align-items: center; }
/* How much of the film: the list is as wide as its words, and the seconds go under it where the two have no room side by side. */
.vd-export-cut-length { display: flex; flex-wrap: wrap; gap: 4px; min-width: 0; }
.vd-export-cut-length .vd-export-cut-how { flex: 1 1 auto; min-width: 0; max-width: 100%; }
.vd-export-cut-seconds { flex: none; width: 84px; }
.vd-export-cut-time { font-variant-numeric: tabular-nums; font-size: 12px; opacity: 0.8; }
.vd-export-cut-line { font-weight: 600; margin-bottom: 4px; }
.vd-export-row { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; }
.vd-export-row.three { grid-template-columns: repeat(3, minmax(0, 1fr)); }
.vd-export-row .vd-export-format { padding: 7px 0 0; }
.vd-export-again { margin-top: 8px; font-size: 12px; color: var(--ink-2); line-height: 1.4; }
.vd-clip.k-caption { background: linear-gradient(180deg, #2f6f8f, #22566f); }
.vd-clip.k-pointer { background: repeating-linear-gradient(135deg, #5a4a1f 0 6px, #4a3d19 6px 12px); }
.vd-clip.selected { border: 2px solid #ffd54a; box-shadow: 0 0 0 1px rgba(0,0,0,0.6), 0 0 12px rgba(255,213,74,0.35); z-index: 2; }
.vd-clip.missing { background: repeating-linear-gradient(45deg, #4a1f25 0 8px, #3a171c 8px 16px); }
.vd-clip-art { position: absolute; left: 0; top: 0; pointer-events: none; }
.vd-clip.k-video .vd-clip-art, .vd-clip.k-image .vd-clip-art { opacity: 0.92; }
.vd-clip-label { position: absolute; left: 0; right: 0; bottom: 0; display: flex; align-items: center; gap: 5px; padding: 2px 7px 3px;
  font-size: 11px; color: #fff; pointer-events: none; background: linear-gradient(180deg, rgba(0,0,0,0) 0%, rgba(0,0,0,0.72) 100%); text-shadow: 0 1px 2px rgba(0,0,0,0.6); }
.vd-clip.k-sound .vd-clip-label, .vd-clip.k-text .vd-clip-label, .vd-clip.k-shape .vd-clip-label, .vd-clip.k-icon .vd-clip-label, .vd-clip.k-wordart .vd-clip-label { top: 0; bottom: auto; background: none; }
.vd-clip.k-text .vd-clip-label, .vd-clip.k-shape .vd-clip-label, .vd-clip.k-icon .vd-clip-label, .vd-clip.k-wordart .vd-clip-label { bottom: 0; top: 0; }
.vd-clip.k-pointer .vd-clip-label { top: 0; bottom: auto; background: none; }
.vd-clip.k-sound .vd-clip-label, .vd-clip.k-pointer .vd-clip-label { padding-right: 24px; }
.vd-clip-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; flex: 1; min-width: 0; font-weight: 600; }
.vd-clip-len { color: rgba(255,255,255,0.75); font-variant-numeric: tabular-nums; font-size: 10px; }
.vd-link { position: absolute; top: 3px; right: 5px; width: 15px; height: 15px; border-radius: 4px; background: rgba(0,0,0,0.5); color: #fff; display: grid; place-items: center; pointer-events: none; }
.vd-tr { position: absolute; top: 0; bottom: 0; left: 0; display: grid; place-items: center; color: #fff; pointer-events: none;
  background: linear-gradient(90deg, rgba(255,255,255,0.0), rgba(255,255,255,0.28)); border-right: 1px dashed rgba(255,255,255,0.7); }
.vd-tr svg { filter: drop-shadow(0 1px 2px rgba(0,0,0,0.6)); }
.vd-trim { position: absolute; top: 0; bottom: 0; width: 8px; cursor: ew-resize; z-index: 3; }
.vd-key { position: absolute; bottom: 3px; width: 9px; height: 9px; margin-left: -5px; box-sizing: border-box; transform: rotate(45deg); cursor: ew-resize; z-index: 4;
  background: #ffd54a; border: 1px solid rgba(0,0,0,0.75); box-shadow: 0 0 0 1px rgba(255,255,255,0.35); }
.vd-key:hover, .vd-key.on { background: #fff; }
.vd-key:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; background: #fff; }
.vd-trim.start { left: 0; }
.vd-trim.end { right: 0; }
.vd-clip:hover .vd-trim, .vd-clip.selected .vd-trim { background: rgba(255, 213, 74, 0.55); }
.vd-clip.selected .vd-trim.start { border-radius: 5px 0 0 5px; }
.vd-clip.selected .vd-trim.end { border-radius: 0 5px 5px 0; }

.vd-inspector { display: flex; flex-direction: column; gap: 4px; font-size: 12.5px; padding: 2px 14px 16px; }
.vd-insp-head { display: flex; align-items: center; gap: 10px; padding: 4px 2px 10px; border-bottom: 1px solid var(--line-soft); }
.vd-insp-kind { width: 30px; height: 30px; border-radius: 8px; display: grid; place-items: center; color: #fff; flex: none; background: #4a5568; }
.vd-insp-kind.k-video { background: #3b5ba8; }
.vd-insp-kind.k-image { background: #6b55b0; }
.vd-insp-kind.k-sound { background: #23896a; }
.vd-insp-kind.k-text { background: #7b4bd1; }
.vd-insp-kind.k-shape { background: #b7792a; }
.vd-insp-kind.k-icon { background: #8a4fb8; }
.vd-insp-kind.k-highlight { background: #c9a227; }
.vd-actions-lines { list-style: none; margin: 0 0 6px; padding: 0; max-height: 220px; overflow: auto; font-size: 12px; }
.vd-actions-lines li { display: flex; gap: 8px; align-items: baseline; padding: 1px 0; }
.vd-actions-out { display: flex; gap: 6px; flex-wrap: wrap; }
.vd-region-zoom-row { border-top: 1px solid var(--rw-border, rgba(127,127,127,0.25)); padding-top: 6px; margin-top: 6px; }
.vd-insp-kind.k-wordart { background: #c2477a; }
.vd-insp-kind.k-textblock { background: #6a55c9; }
.vd-insp-kind.k-chart { background: #2f8f8a; }
.vd-insp-kind.k-project { background: var(--accent); }
.vd-insp-title { display: flex; flex-direction: column; min-width: 0; }
.vd-insp-title strong { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.vd-insp-title small { color: var(--ink-3); }
.vd-insp-section { padding: 8px 0 10px; border-bottom: 1px solid var(--line-soft); }
.vd-insp-section h3 { margin: 0 0 6px; font-size: 11px; text-transform: uppercase; letter-spacing: 0.05em; color: var(--ink-3); font-weight: 700; }
.vd-prop { display: flex; align-items: center; gap: 8px; min-height: 30px; }
.vd-prop-label { width: 92px; flex: none; color: var(--ink-2); }
.vd-prop-value { flex: 1; min-width: 0; display: flex; align-items: center; gap: 4px; }
.vd-prop-value .rw-select, .vd-prop-value select { flex: 1; min-width: 0; }
.vd-prop-note { color: var(--ink-3); font-size: 12px; }
.vd-motion-points { display: flex; align-items: center; gap: 6px; margin: 4px 0; }
.vd-motion-count { flex: 1; min-width: 0; text-align: center; font-variant-numeric: tabular-nums; }
.vd-motion .rw-btn { margin-top: 6px; }
.vd-motion-times { display: flex; flex-wrap: wrap; gap: 4px; margin: 2px 0 6px; }
.vd-motion-time.on { background: var(--accent); color: #fff; }
.vd-motion-points .rw-btn { margin-top: 0; }
.vd-num { width: 76px; }
.vd-num-unit { display: inline-flex; align-items: center; gap: 6px; min-width: 0; }
.vd-unit { color: var(--ink-2); font-size: 11.5px; white-space: nowrap; }
.vd-slider { display: flex; align-items: center; gap: 6px; flex: 1; min-width: 0; }
.vd-slider input { flex: 1; width: 0; accent-color: var(--accent); min-width: 0; }
.vd-slider-value { flex: none; min-width: 38px; white-space: nowrap; text-align: end; font-variant-numeric: tabular-nums; color: var(--ink-2); font-size: 11.5px; }
.vd-text { width: 100%; resize: vertical; margin-bottom: 6px; font: inherit; box-sizing: border-box; }
.vd-swatches { display: flex; gap: 4px; flex-wrap: wrap; }
.vd-swatch { width: 20px; height: 20px; border-radius: 50%; border: 1px solid var(--line-strong); cursor: pointer; padding: 0; }
.vd-swatch.on { box-shadow: 0 0 0 2px var(--surface), 0 0 0 4px var(--accent); }
.vd-warn { color: #c0392b; font-size: 12px; margin-top: 4px; }
.vd-marker-row { display: flex; align-items: center; gap: 4px; margin-bottom: 4px; }
.vd-marker-row .rw-input { flex: 1; min-width: 0; }
.vd-marker-time { border: 0; background: var(--sunken); border-radius: 5px; padding: 4px 6px; font-variant-numeric: tabular-nums; font-size: 11.5px; color: var(--ink-2); cursor: pointer; }
.vd-source { display: flex; align-items: center; gap: 6px; padding: 3px 0; color: var(--ink-2); }
.vd-source.missing { color: #c0392b; }
.vd-source-name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.vd-source-len { color: var(--ink-3); font-variant-numeric: tabular-nums; font-size: 11.5px; }
.flip-x svg { transform: scaleX(-1); }
.turn-90 svg { transform: rotate(90deg); }

.vd-title-btn { min-width: 64px; }
.vd-title-tile { width: 44px; height: 26px; border-radius: 4px; background: linear-gradient(135deg, #3b4a6b, #1c2333); position: relative; overflow: hidden; display: block; margin-bottom: 2px; box-shadow: inset 0 0 0 1px rgba(0,0,0,0.25); }
.vd-title-tile .band, .vd-title-tile .words { position: absolute; display: block; }
.vd-title-tile.p-title .words { left: 9px; right: 9px; top: 10px; height: 5px; background: #fff; border-radius: 2px; }
.vd-title-tile.p-lowerThird .band { left: 3px; bottom: 3px; width: 26px; height: 8px; background: var(--accent); border-radius: 2px; }
.vd-title-tile.p-lowerThird .words { left: 5px; bottom: 5px; width: 16px; height: 3px; background: #fff; border-radius: 1px; }
.vd-title-tile.p-endCard { background: #101218; }
.vd-title-tile.p-endCard .words { left: 11px; right: 11px; top: 9px; height: 7px; background: #fff; border-radius: 2px; }
.vd-title-tile.p-callout .words { right: 4px; top: 3px; width: 18px; height: 7px; background: var(--accent); border-radius: 4px; }
.vd-ribbon-field { display: flex; flex-direction: column; gap: 4px; font-size: 11.5px; color: var(--ink-2); padding: 2px 6px; }

.vd-export-format { font-weight: 600; padding: 2px 0 6px; }

/* A picture in picture's corner, picked from four small frames. */
.vd-corners { display: inline-grid; grid-template-columns: repeat(2, 28px); gap: 4px; direction: ltr; }
.vd-corner { width: 28px; height: 18px; padding: 0; border: 1px solid var(--line-strong); border-radius: 4px; background: var(--surface); position: relative; cursor: pointer; }
.vd-corner:hover { border-color: var(--accent-line); background: var(--hover); }
.vd-corner i { position: absolute; width: 9px; height: 6px; border-radius: 1.5px; background: var(--ink-3); }
.vd-corner.c-tl i { top: 2px; left: 2px; }
.vd-corner.c-tr i { top: 2px; right: 2px; }
.vd-corner.c-bl i { bottom: 2px; left: 2px; }
.vd-corner.c-br i { bottom: 2px; right: 2px; }
.vd-corner.on { border-color: var(--accent); box-shadow: 0 0 0 2px var(--accent-soft); }
.vd-corner.on i { background: var(--accent); }
.vd-inset-full { margin-top: 6px; }
.vd-start-actions { display: flex; gap: 10px; justify-content: center; flex-wrap: wrap; margin-top: 14px; }
.vd-export-line { margin-bottom: 10px; font-variant-numeric: tabular-nums; }
.vd-export-speed { margin-top: 8px; font-size: 12px; color: var(--ink-2); font-variant-numeric: tabular-nums; }
`;
