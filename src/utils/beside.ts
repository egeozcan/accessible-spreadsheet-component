/** Placing something that belongs to a cell beside it, so that the cell stays in view. */

export interface CellBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

const GAP = 6;
const MARGIN = 4;

/**
 * Inline styles for a box of at most `width` by `height` px that belongs to
 * a cell: at its right, or at its left, or under or over it where neither
 * has room (a narrow page). `view` is what both are in; before it has a size
 * (0) everything fits. The box is as tall as there is room for, and never
 * over the cell, unless it would be less than `least` px tall: then it is
 * from the top of the view on.
 */
export function beside(cell: CellBox, width: number, height: number, view: { width: number; height: number }, least = 0): Record<string, string> {
  const right = cell.left + cell.width + GAP;
  const px = (n: number) => `${Math.max(0, Math.round(n))}px`;
  if (!view.width || !view.height) return { left: px(right), top: px(cell.top), width: px(width) };
  const wide = Math.min(width, view.width - 2 * MARGIN);
  const top = Math.max(MARGIN, Math.min(cell.top, view.height - height - MARGIN));
  const side = { top: px(top), width: px(wide), 'max-height': px(view.height - top - MARGIN) };
  if (right + wide + MARGIN <= view.width) return { left: px(right), ...side };
  if (cell.left - GAP - wide >= MARGIN) return { left: px(cell.left - GAP - wide), ...side };
  const left = px(Math.max(MARGIN, Math.min(cell.left, view.width - wide - MARGIN)));
  const under = cell.top + cell.height + GAP;
  const [below, above] = [view.height - under - MARGIN, cell.top - GAP - MARGIN];
  if (Math.max(below, above) < Math.min(least, height)) return { left, top: px(MARGIN), width: px(wide), 'max-height': px(view.height - 2 * MARGIN) };
  if (below >= height || below >= above) return { left, top: px(under), width: px(wide), 'max-height': px(below) };
  return { left, bottom: px(view.height - cell.top + GAP), width: px(wide), 'max-height': px(above) };
}
