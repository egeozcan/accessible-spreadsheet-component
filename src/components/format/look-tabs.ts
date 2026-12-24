/** The tabs for how a cell looks, but for its borders: alignment, font and fill; and its protection. */
import { type TemplateResult, html, nothing } from 'lit';
import { contrastRatio, parseColor } from '../../formats/contrast.js';
import { formatNumber } from '../../formats/number.js';
import { type TabContext, choiceField, colorField, formatOf, setFormat, toggleField, typedField } from './context.js';
import { MIXED } from './draft.js';

const FONTS: readonly string[] = ['Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana', 'monospace', 'sans-serif', 'serif'];

export function alignmentTab(tab: TabContext): TemplateResult {
  const horizontal = formatOf(tab, 'textAlign');
  const vertical = formatOf(tab, 'verticalAlign');
  const wrap = formatOf(tab, 'wrap');
  return html`
    ${choiceField(
      tab, 'format-horizontal', tab.t('horizontal'),
      [['general', tab.t('alignGeneral')], ['left', tab.t('alignLeft')], ['center', tab.t('alignCenter')], ['right', tab.t('alignRight')]],
      horizontal === MIXED ? MIXED : (horizontal ?? 'general'),
      (value) => setFormat(tab, { textAlign: value === 'general' ? undefined : value })
    )}
    ${choiceField(
      tab, 'format-vertical', tab.t('vertical'),
      [['general', tab.t('alignGeneral')], ['top', tab.t('alignTop')], ['middle', tab.t('alignMiddle')], ['bottom', tab.t('alignBottom')]],
      vertical === MIXED ? MIXED : (vertical ?? 'general'),
      (value) => setFormat(tab, { verticalAlign: value === 'general' ? undefined : value })
    )}
    ${typedField(tab, 'indent', 'indent', tab.t('indent'), tab.t('indentHint'))}
    ${toggleField('format-wrap', tab.t('wrap'), wrap === MIXED ? 'mixed' : !!wrap, (on) => setFormat(tab, { wrap: on || undefined }))}
  `;
}

const STYLES = [
  ['bold', 'bold'],
  ['italic', 'italic'],
  ['underline', 'underline'],
  ['strikethrough', 'strikethrough'],
] as const;

export function fontTab(tab: TabContext, colors: { text: string; background: string }): TemplateResult {
  const toolbar = tab.l10n.strings.toolbar;
  return html`
    ${typedField(tab, 'family', 'fontFamily', tab.t('family'), tab.t('familyHint'), FONTS)}
    ${typedField(tab, 'size', 'fontSize', tab.t('size'), tab.t('sizeHint'))}
    <fieldset>
      <legend>${tab.t('styles')}</legend>
      <div class="row">
        ${STYLES.map(([key, label]) => {
          const value = formatOf(tab, key);
          return toggleField(`format-${key}`, tab.l10n.t(toolbar[label]), value === MIXED ? 'mixed' : !!value, (on) => setFormat(tab, { [key]: on || undefined }));
        })}
      </div>
    </fieldset>
    ${colorField(tab, 'format-text-color', tab.t('textColor'), formatOf(tab, 'textColor'), (textColor) => setFormat(tab, { textColor }), { none: tab.t('automatic'), start: '#000000' })}
    ${contrastNote(tab, colors)}
  `;
}

export function fillTab(tab: TabContext, colors: { text: string; background: string }): TemplateResult {
  return html`
    ${colorField(tab, 'format-fill-color', tab.t('fillColor'), formatOf(tab, 'backgroundColor'), (backgroundColor) => setFormat(tab, { backgroundColor }), { none: tab.t('noFill'), start: '#ffffff' })}
    ${contrastNote(tab, colors)}
  `;
}

/** How well text can be read on the fill, once either is set. */
function contrastNote(tab: TabContext, own: { text: string; background: string }): unknown {
  const text = formatOf(tab, 'textColor');
  const fill = formatOf(tab, 'backgroundColor');
  if (text === MIXED || fill === MIXED || (!text && !fill)) return nothing;
  const front = parseColor(text ?? own.text);
  const back = parseColor(fill ?? own.background);
  if (!front || !back) return nothing;
  const ratio = contrastRatio(front, back);
  // Rounded down, so that 4.49 is not said to be 4.5
  const shown = formatNumber(Math.floor(ratio * 10) / 10, { type: 'number', decimals: 1 }, tab.l10n.locale);
  return html`<p class="hint">${tab.t(ratio >= 4.5 ? 'contrast' : 'contrastLow', { ratio: shown })}</p>`;
}

export function protectionTab(tab: TabContext, sheetProtected: boolean): TemplateResult {
  const { draft, selection } = tab;
  const locked = draft.unlocked === undefined ? selection.locked : !draft.unlocked;
  return toggleField('format-locked', tab.t('locked'), locked, (on) => tab.touch({ unlocked: !on }), {
    hint: tab.t(sheetProtected ? 'lockedSheet' : 'lockedHint'),
    disabled: sheetProtected,
  });
}
