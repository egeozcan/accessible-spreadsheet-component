import { type TemplateResult, html, nothing } from 'lit';
import { CURRENCY_SYMBOLS, DATE_CODES, DEFAULT_CHOICE, FORMAT_CATEGORIES, FRACTION_CODES, type FormatCategory, type FormatChoice, NEGATIVE_STYLES, TIME_CODES, choiceOfFormat, formatOfChoice } from '../../formats/categories.js';
import { parseFormatCode } from '../../formats/code.js';
import { colorName } from '../../formats/describe.js';
import { canonicalizeFormatCode, localizeFormatCode } from '../../formats/localize.js';
import { formatCodeOf } from '../../formats/options.js';
import { renderNumber, renderText } from '../../formats/render.js';
import type { Localization } from '../../i18n/messages.js';
import type { NumberFormatOptions } from '../../types.js';
import { type TabContext, choiceField, formatOf, setFormat } from './context.js';
import { MIXED, readTyped } from './draft.js';

/** Shown for an empty cell: a number, a day and time. */
const STAND_IN = 1234.5;
const STAND_IN_DATE = 46_356.5625;

/** What new choices start with: the reader's own currency. */
export const startChoice = (l10n: Localization): FormatChoice => ({ ...DEFAULT_CHOICE, symbol: l10n.locale.currency.symbol });

/** A code typed by the reader, stored, or why it can't be. */
export const readCode = (text: string, l10n: Localization) => canonicalizeFormatCode(text, l10n.locale);

function sampleOf(tab: TabContext, format: NumberFormatOptions | undefined, category: FormatCategory): { text: string; said: string } {
  const { l10n, cell } = tab;
  const parsed = parseFormatCode(formatCodeOf(format));
  if (!parsed) return { text: '', said: '' };
  if (cell.value === null && cell.text !== '') {
    const { text } = renderText(cell.text, parsed);
    return { text, said: text };
  }
  const rendered = renderNumber(cell.value ?? (category === 'date' || category === 'time' ? STAND_IN_DATE : STAND_IN), parsed, l10n.locale);
  const { strings } = l10n;
  let said = rendered.text;
  if (rendered.unshowable) said = l10n.t(strings.format.negativeDate);
  else if (rendered.negative) said = tab.t('negativeNumber', { value: rendered.text.replace(/[()]/g, '') });
  const colored = (text: string) => (rendered.color ? tab.t('sampleColored', { text: text.trim(), color: colorName(rendered.color, l10n) }) : text);
  return { text: colored(rendered.text), said: colored(said) };
}

/** What the sample says, for the dialog's status region. */
export function sampleText(tab: TabContext, choice: FormatChoice | null): string {
  const format = formatOf(tab, 'numberFormat');
  return format === MIXED ? '' : sampleOf(tab, format, choice?.category ?? 'general').said;
}

/**
 * @param choice - What was chosen; null while the selected cells differ
 * @param choose - Keeps the choice, and sets the format it makes
 */
export function numberTab(tab: TabContext, choice: FormatChoice | null, choose: (choice: FormatChoice) => void): TemplateResult {
  const { l10n, draft, codes } = tab;
  const strings = l10n.strings.format;
  const format = formatOf(tab, 'numberFormat');
  const shown = (code: string, value: number) => {
    const parsed = parseFormatCode(code);
    return parsed ? renderNumber(value, parsed, l10n.locale).text.trim() : code;
  };
  const pick = (category: FormatCategory) => {
    const before = choice ?? startChoice(l10n);
    const lists: Partial<Record<FormatCategory, readonly string[]>> = { date: dateCodes(l10n), time: TIME_CODES, fraction: FRACTION_CODES };
    const list = lists[category];
    const next: FormatChoice = { ...before, category };
    if (list && !list.includes(before.code)) next.code = list[0];
    if (category === 'custom') next.code = formatCodeOf(format === MIXED ? undefined : format);
    if ((category === 'currency' || category === 'accounting') && next.symbol === '') next.symbol = l10n.locale.currency.symbol;
    choose(next);
  };
  const codeList = (all: readonly string[], value: number) => {
    const list = all.includes(choice!.code) ? all : [choice!.code, ...all];
    return tab.select('format-type', tab.t('type'), list.map((code) => [code, shown(code, value)] as const), choice!.code, (code) => choose({ ...choice!, code }));
  };

  const { category } = choice ?? {};
  const hasDecimals = category && ['number', 'currency', 'accounting', 'percent', 'scientific'].includes(category);
  const hasNegatives = category === 'number' || category === 'currency';
  const typed = draft.typed.decimals;
  const decimals = typed === undefined ? null : readTyped('decimals', typed);
  const typedCode = draft.typed.code;
  const problem = typedCode === undefined ? null : readCode(typedCode, l10n).problem;
  const hint = category === 'general' || category === 'accounting' || category === 'text' ? l10n.t(strings.categoryHints[category]) : '';
  const known = [...new Set([...codes, ...FORMAT_STARTS])];

  return html`
    ${choiceField(tab, 'format-category', tab.t('category'), FORMAT_CATEGORIES.map((c) => [c, l10n.t(strings.categories[c])] as const), category ?? MIXED, pick)}
    ${hint ? html`<p class="hint">${hint}</p>` : nothing}
    ${hasDecimals
      ? tab.text('format-decimals', tab.t('decimals'), typed ?? String(choice!.decimals), (text) => {
          const read = readTyped('decimals', text);
          tab.touch({ typed: { ...draft.typed, decimals: text } });
          if ('value' in read) choose({ ...choice!, decimals: read.value as number });
        }, { number: true, error: decimals && 'problem' in decimals ? tab.t(decimals.problem) : undefined })
      : nothing}
    ${category === 'number'
      ? html`<label class="check"
          ><input type="checkbox" id="format-thousands" .checked=${choice!.thousands} @change="${(e: Event) =>
            choose({ ...choice!, thousands: (e.target as HTMLInputElement).checked })}" />${tab.t('thousands')}</label
        >`
      : nothing}
    ${category === 'currency' || category === 'accounting'
      ? tab.select(
          'format-symbol', tab.t('symbol'),
          [...new Set([l10n.locale.currency.symbol, choice!.symbol, ...CURRENCY_SYMBOLS])]
            .filter((s) => s !== '' || category === 'accounting')
            .concat(category === 'accounting' && choice!.symbol !== '' ? [''] : [])
            .map((s) => [s, s || tab.t('noSymbol')] as const),
          choice!.symbol, (symbol) => choose({ ...choice!, symbol })
        )
      : nothing}
    ${hasNegatives
      ? tab.select(
          'format-negatives', tab.t('negatives'),
          NEGATIVE_STYLES.map((negatives) => {
            const example = formatOfChoice({ ...choice!, negatives });
            return [negatives, `${shown(formatCodeOf(example), -STAND_IN)} (${l10n.t(strings.negativeStyles[negatives])})`] as const;
          }),
          choice!.negatives, (negatives) => choose({ ...choice!, negatives })
        )
      : nothing}
    ${category === 'date' ? codeList(dateCodes(l10n), STAND_IN_DATE) : nothing}
    ${category === 'time' ? codeList(TIME_CODES, STAND_IN_DATE % 1) : nothing}
    ${category === 'fraction' ? codeList(FRACTION_CODES, tab.cell.value ?? 1.25) : nothing}
    ${category === 'custom'
      ? html`${tab.text('format-code', tab.t('code'), typedCode ?? localizeFormatCode(choice!.code, l10n.locale), (text) => {
            const { code, problem: wrong } = readCode(text, l10n);
            tab.touch({ typed: { ...draft.typed, code: text } });
            if (!wrong) choose({ ...choice!, code: code || 'General' });
          }, {
            hint: tab.t('codeHint'),
            error: problem ? tab.t('problemAt', { problem: l10n.t(strings.problems[problem.reason]), position: problem.position + 1 }) : undefined,
          })}
          ${tab.select('format-known-codes', tab.t('knownCodes'), [['', tab.t('pickCode')], ...known.map((code) => [code, localizeFormatCode(code, l10n.locale)] as const)], '', (code) => {
            if (!code) return;
            tab.touch({ typed: { ...draft.typed, code: undefined } });
            choose({ ...choice!, code });
          })}`
      : nothing}
    <div class="field">
      <span class="label" id="format-sample-label">${tab.t('sample')}</span>
      <output class="sample" aria-hidden="true">${format === MIXED ? tab.t('mixed') : problem ? '' : sampleOf(tab, format, category ?? 'general').text}</output>
    </div>
  `;
}

const FORMAT_STARTS: readonly string[] = ['0', '0.00', '#,##0', '#,##0.00', '#,##0;[Red](#,##0)', '0%', '0.00E+00', '# ?/?', 'yyyy-mm-dd', 'h:mm', '[h]:mm', '0.0,,"M"', '@'];

function dateCodes(l10n: Localization): readonly string[] {
  const own = formatCodeOf({ type: 'date', datePattern: l10n.locale.date.pattern });
  return [own, ...DATE_CODES.filter((code) => code !== own)];
}

/** Keep a choice's format in the draft. */
export function setNumberFormat(tab: TabContext, choice: FormatChoice): void {
  const format = formatOfChoice(choice);
  if (format !== null) setFormat(tab, { numberFormat: format });
}

export const choiceFor = (tab: TabContext): FormatChoice | null => {
  const format = formatOf(tab, 'numberFormat');
  return format === MIXED ? null : choiceOfFormat(format, startChoice(tab.l10n));
};
