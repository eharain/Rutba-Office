// Where the page's selection begins, as an offset into the text of the
// element it is in (S25): for views whose words are in the page itself, such
// as the PDF app's text layer, where the browser's selection is the only
// record of what the person selected. Text nodes count as they are and a
// line break (BR) as one line end, as the views build their text.
//
// Only node fields are read (nodeType, nodeValue, nodeName, childNodes,
// parentNode), so a test can hand it a plain tree.

const TEXT = 3;

/** The text of a node as the views read it: text as it is, a BR as a line end. */
export function textOf(node) {
  if (!node) return '';
  if (node.nodeType === TEXT) return node.nodeValue || '';
  if (node.nodeName === 'BR') return '\n';
  let s = '';
  for (const c of node.childNodes || []) s += textOf(c);
  return s;
}

/** How far into `root`'s text the point (container, offset) is, as a DOM range gives it; -1 when it is not in root. */
export function offsetIn(root, container, offset) {
  let total = 0;
  const go = (n) => {
    if (n === container) {
      if (n.nodeType === TEXT) total += Math.min(offset, (n.nodeValue || '').length);
      else {
        const kids = n.childNodes || [];
        for (let k = 0; k < offset && k < kids.length; k++) total += textOf(kids[k]).length;
      }
      return true;
    }
    if (n.nodeType === TEXT) { total += (n.nodeValue || '').length; return false; }
    if (n.nodeName === 'BR') { total += 1; return false; }
    for (const c of n.childNodes || []) if (go(c)) return true;
    return false;
  };
  return go(root) ? total : -1;
}

/** The nearest element from `node` up that `test` accepts, or null. */
export function upTo(node, test) {
  for (let n = node; n; n = n.parentNode) if (n.nodeType === 1 && test(n)) return n;
  return null;
}

/**
 * The selection's start inside the element `find` picks from its container's
 * ancestors: { element, offset, selected } with the offset into
 * textOf(element), or null when nothing is selected or the selection is not
 * in such an element.
 */
export function selectionStart(selection, find) {
  if (!selection || selection.isCollapsed || !selection.rangeCount) return null;
  const range = selection.getRangeAt(0);
  const selected = String(selection.toString?.() ?? '');
  if (!selected.trim()) return null;
  const element = upTo(range.startContainer, find);
  if (!element) return null;
  const offset = offsetIn(element, range.startContainer, range.startOffset);
  return offset < 0 ? null : { element, offset, selected };
}
