/** What the toolbar's font and border controls offer; the Format cells dialog has the same fonts. */
import { type TemplateResult, svg } from 'lit';
import { type BorderPreset, RANGE_EDGES, presetEdges } from '../../formats/borders.js';
import type { RangeEdge } from '../../types.js';

export const FONTS: readonly string[] = ['Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana', 'monospace', 'sans-serif', 'serif'];

/** The Borders menu; null for a separator. */
export const BORDER_MENU: ReadonlyArray<BorderPreset | null> = ['bottom', 'top', 'left', 'right', null, 'none', 'all', 'outline', 'inside'];

const LINES: Record<RangeEdge, string> = {
  top: 'M2 2.5h12', bottom: 'M2 13.5h12', left: 'M2.5 2v12', right: 'M13.5 2v12', insideHorizontal: 'M2 8h12', insideVertical: 'M8 2v12',
};

/** Four cells with the lines of a preset drawn heavier. */
export function borderIcon(preset: BorderPreset): TemplateResult<2> {
  const drawn = preset === 'none' ? {} : presetEdges(preset, { style: 'thin' });
  return svg`${RANGE_EDGES.map((edge) => (edge in drawn ? svg`<path d="${LINES[edge]}" stroke-width="2"/>` : svg`<path d="${LINES[edge]}" stroke-width="1" stroke-dasharray="1 2" stroke-linecap="butt"/>`))}`;
}
