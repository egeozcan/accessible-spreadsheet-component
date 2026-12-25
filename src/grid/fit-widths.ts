/** Column widths that fit what the cells show. */
import type { CellProbe } from '../controllers/cell-probe.js';
import type { CellData, CellFormat, GridData } from '../types.js';
import { parseKey } from '../types.js';
import { type MergeIndex, NO_MERGES } from '../merges/merge.js';
import { onOneLine, plainBreaks } from '../utils/line-breaks.js';
import { cellRoom } from './cell-look.js';

/** The right border, and a little room so that text isn't cut off. */
const SPARE = 7;

/** Text widths from a canvas, for where the probe can't tell (no layout); null without one. */
function canvasMeasure(host: Element): ((text: string, format: CellFormat | undefined) => number) | null {
  let canvas: CanvasRenderingContext2D | null = null;
  try {
    canvas = document.createElement('canvas').getContext('2d');
  } catch {
    // Not every DOM has one
  }
  if (!canvas) return null;
  const { fontFamily, fontSize } = getComputedStyle(host);
  const base = parseFloat(fontSize) || 13;
  return (text, format) => {
    const family = [format?.fontFamily, fontFamily || 'sans-serif'].filter(Boolean).join(', ');
    canvas.font = `${format?.italic ? 'italic ' : ''}${format?.bold ? 'bold ' : ''}${format?.fontSize ?? base}px ${family}`;
    return canvas.measureText(text).width;
  };
}

/**
 * The widest cell of each column in px, over all stored cells and not only
 * those that are drawn; 0 for a column that shows nothing. Merged cells
 * don't count, as in Excel: the width of one column isn't theirs.
 *
 * @param shown - The text a cell shows
 * @param host - The grid, whose font cells have unless they set one
 */
export function fitWidths(
  data: GridData,
  cols: readonly number[],
  rows: number,
  shown: (key: string, cell: CellData) => string,
  probe: CellProbe,
  host: Element,
  merges: MergeIndex = NO_MERGES
): Map<number, number> {
  const widest = new Map(cols.map((col) => [col, 0]));
  let fallback: ReturnType<typeof canvasMeasure> | undefined;
  for (const [key, cell] of data) {
    if (!cell.displayValue) continue;
    const { row, col } = parseKey(key);
    const current = widest.get(col);
    if (current === undefined || row >= rows || merges.mergeAt({ row, col })) continue;
    const measure = (text: string): number => {
      const width = probe.width(text, cell.format);
      if (width > 0) return width;
      fallback ??= canvasMeasure(host) ?? ((t, format) => t.length * (format?.fontSize ?? 13) * 0.6);
      return fallback(text, cell.format);
    };
    const text = shown(key, cell);
    // Line breaks show only where the text wraps
    const measured = cell.format?.wrap ? Math.max(...plainBreaks(text).split('\n').map(measure)) : measure(onOneLine(text));
    const { left, right } = cellRoom(cell.format);
    const width = Math.ceil(measured) + left + right + SPARE;
    if (measured > 0 && width > current) widest.set(col, width);
  }
  return widest;
}

