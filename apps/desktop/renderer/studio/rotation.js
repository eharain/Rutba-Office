// Which scenes Auto on Rotate goes round (B239). The scenes marked "In the
// rotation" when two or more are; otherwise the cameras' scenes and the wide
// one, with or without a band, a picture or a web page over the camera;
// otherwise the scenes that show something and nothing of the computer. A
// scene with the screen or a window in it goes on air by itself only when the
// person marked it, since what is on the screen may not be for the audience.

import { applyScene, normaliseStack } from '@rutba/studio/stack';

/**
 * @param {{ key: string, layers?: { id: string }[] }[]} scenes the scenes there are
 * @param {{ id: string, kind: string }[]} items the sources there are
 * @param {string[]} marked the keys marked "In the rotation"
 * @returns {string[]} the keys to go round, in the scenes' order when none are marked
 */
export function rotationKeys(scenes, items, marked = []) {
  const there = new Set(scenes.map((sc) => sc.key));
  const chosen = marked.filter((k) => there.has(k));
  if (chosen.length > 1) return chosen;
  const kinds = (sc) => (sc.layers || []).map((l) => items.find((it) => it.id === l.id)?.kind).filter(Boolean);
  const safe = scenes.filter((sc) => { const k = kinds(sc); return k.length > 0 && !k.includes('screen') && !k.includes('window'); });
  const cams = safe.filter((sc) => sc.key === 'wide' || kinds(sc).includes('camera'));
  return (cams.length > 1 ? cams : safe).map((sc) => sc.key);
}

/**
 * What an automatic shot is made from while a shot is held on air (B240).
 * What is worked on now, so a title or a source added in Arrange goes out with
 * the next shot; while Arrange is still open, what was held, so nothing half
 * done goes out.
 * @param {object|null} air the stack held on air, or null when nothing is held
 * @param {object} stack the stack being worked on
 */
export const shotsFrom = (air, stack, arranging = false) => (air && arranging ? air : stack);

/** The stack on air after an automatic shot of a scene, made from the present sources and not the ones held. */
export const automaticShot = (air, stack, scene, arranging = false) => normaliseStack(applyScene(shotsFrom(air, stack, arranging), scene));
