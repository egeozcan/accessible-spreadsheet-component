import { type TemplateResult, html, nothing } from 'lit';
import { inlineStyle } from '../../directives/inline-style.js';
import { BORDER_STYLES, type BorderPreset, RANGE_EDGES, edgeCss, presetEdges } from '../../formats/borders.js';
import { edgeName } from '../../formats/describe.js';
import type { BorderEdge, BorderStyle, RangeEdge } from '../../types.js';
import { type TabContext, colorField } from './context.js';
import { currentEdge } from './draft.js';

const PRESETS: readonly BorderPreset[] = ['none', 'outline', 'inside', 'all'];

const sameLine = (a: BorderEdge, b: BorderEdge) => a.style === b.style && a.color === b.color;

/** @param line - The line that is drawn next */
export function borderTab(tab: TabContext, line: BorderEdge, setLine: (line: BorderEdge) => void): TemplateResult {
  const { l10n, draft, selection } = tab;
  const names = l10n.strings.format.presetNames;
  const edges = RANGE_EDGES.filter((edge) => (edge === 'insideHorizontal' ? selection.rows > 1 : edge === 'insideVertical' ? selection.cols > 1 : true));
  const draw = (change: Partial<Record<RangeEdge, BorderEdge | null>>) => {
    const borders = { ...draft.borders };
    for (const edge of edges) if (change[edge] !== undefined) borders[edge] = change[edge];
    tab.touch({ borders });
  };
  const toggle = (edge: RangeEdge) => {
    const now = currentEdge(edge, draft, selection);
    // Pressed again it goes away; with another line chosen it is drawn anew
    draw({ [edge]: now !== null && now !== 'mixed' && sameLine(now, line) ? null : line });
  };
  return html`
    <p class="hint">${tab.t('edgesHint')}</p>
    ${tab.select('format-line-style', tab.t('lineStyle'), BORDER_STYLES.map((style) => [style, l10n.t(l10n.strings.format.lineStyles[style])] as const), line.style, (style: BorderStyle) =>
      setLine({ ...line, style })
    )}
    <div class="line-sample" aria-hidden="true" style=${inlineStyle({ 'border-top': edgeCss(line) })}></div>
    ${colorField(tab, 'format-line-color', tab.t('lineColor'), line.color, (color) => setLine(color === undefined ? { style: line.style } : { ...line, color }), { none: tab.t('automatic'), start: '#000000' })}
    <fieldset>
      <legend>${tab.t('presets')}</legend>
      <div class="row">
        ${PRESETS.map((preset) => html`<button type="button" id="format-preset-${preset}" ?disabled=${preset === 'inside' && edges.length === 4} @click="${() => draw(presetEdges(preset, line))}">${l10n.t(names[preset])}</button>`)}
      </div>
    </fieldset>
    <fieldset>
      <legend>${tab.t('edges')}</legend>
      <div class="border-edges">
        <div class="row">
          ${edges.map((edge) => {
            const now = currentEdge(edge, draft, selection);
            return html`<button
              type="button" class="toggle" id="format-edge-${edge}"
              aria-pressed="${now === 'mixed' ? 'mixed' : String(now !== null)}"
              @click="${() => toggle(edge)}"
            >${l10n.t(names[edge])}${now && now !== 'mixed' ? html`<span class="sr-only">, ${edgeName(now, l10n)}</span>` : nothing}</button>`;
          })}
        </div>
        ${preview(tab, edges)}
      </div>
    </fieldset>
  `;
}

/** The selection as up to 2 by 2 cells. Decorative: the buttons say the same. */
function preview(tab: TabContext, edges: readonly RangeEdge[]): TemplateResult {
  const at = (edge: RangeEdge) => {
    const now = edges.includes(edge) ? currentEdge(edge, tab.draft, tab.selection) : null;
    return now === 'mixed' ? '3px dotted #9aa0a6' : now ? edgeCss(now) : '1px dashed transparent';
  };
  const rows = edges.includes('insideHorizontal') ? [0, 1] : [0];
  const cols = edges.includes('insideVertical') ? [0, 1] : [0];
  return html`<div class="border-preview" aria-hidden="true">
    ${rows.map(
      (row) => html`<div class="border-preview-row">
        ${cols.map(
          (col) => html`<div style=${inlineStyle({
            'border-top': row === 0 ? at('top') : 'none',
            'border-bottom': at(row === rows.length - 1 ? 'bottom' : 'insideHorizontal'),
            'border-left': col === 0 ? at('left') : 'none',
            'border-right': at(col === cols.length - 1 ? 'right' : 'insideVertical'),
          })}><span></span></div>`
        )}
      </div>`
    )}
  </div>`;
}
