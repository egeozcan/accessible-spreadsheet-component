import { describe, expect, it } from 'vitest';
import {
  ConditionalFormatEvaluator,
  DATE_PERIOD_TEXT,
  ICON_SET_LABELS,
  ICON_SET_NAMES,
  datePeriodText,
  describeCondition,
  iconSetLabels,
  iconSetName,
  localizeOperand,
  type ConditionalFormatSource,
} from '../conditional-format.js';
import { DEFAULT_LOCALIZATION, Localization, resolveLocalization } from '../../i18n/messages.js';
import { pseudoStrings } from '../../i18n/__tests__/pseudo.js';
import { enStrings } from '../../i18n/strings-en.js';
import { EN_US } from '../../locale/locale.js';
import type { ConditionalFormatRule, ConditionalIconSetName } from '../../types.js';
import type { SortValue } from '../sort.js';

const tr = resolveLocalization('tr');
const enExplicit = resolveLocalization('en-US');

function sourceOf(values: number[]): ConditionalFormatSource {
  return {
    valueAt: (row) => (row < values.length ? { kind: 'number', value: values[row] } : { kind: 'blank' }),
    forEachValue: (_range, visit) => values.forEach((value) => visit({ kind: 'number', value })),
    evaluate: (): SortValue => ({ kind: 'blank' }),
    today: () => 46000,
  };
}

const column = (rows: number) => ({ start: { row: 0, col: 0 }, end: { row: rows - 1, col: 0 } });

describe('conditional-format messages', () => {
  it('keep the English tables the engine exports', () => {
    for (const icons of Object.keys(ICON_SET_LABELS) as ConditionalIconSetName[]) {
      expect(iconSetLabels(icons)).toEqual(ICON_SET_LABELS[icons]);
      expect(iconSetName(icons)).toBe(ICON_SET_NAMES[icons]);
    }
    for (const [period, text] of Object.entries(DATE_PERIOD_TEXT)) {
      expect(datePeriodText(period as keyof typeof DATE_PERIOD_TEXT)).toBe(text);
    }
  });

  it('describe conditions in Turkish, with numbers and formulas the Turkish way', () => {
    expect(describeCondition({ type: 'cellValue', operator: 'greaterThan', value: 1.5 }, tr)).toBe(
      '1,5 değerinden büyük'
    );
    expect(describeCondition({ type: 'cellValue', operator: 'between', value: 1.5, value2: '=MAX($A$1,2.5)' }, tr)).toBe(
      '1,5 ile =MAX($A$1;2,5) arasında'
    );
    expect(describeCondition({ type: 'top', rank: 10, percent: true }, tr)).toBe('ilk %10');
    expect(describeCondition({ type: 'date', period: 'last7Days' }, tr)).toBe('tarihi son 7 gün içinde');
    expect(describeCondition({ type: 'formula', formula: '=AND($A1>0.5,$B1<2)' }, tr)).toBe(
      'formül =AND($A1>0,5;$B1<2)'
    );
    expect(describeCondition({ type: 'iconSet', icons: 'arrows5' }, tr)).toBe('simge kümesi, 5 ok');
    expect(iconSetLabels('bars5', tr)[2]).toBe('4 çubuktan 2 tanesi dolu');
  });

  it('show operands as stored unless a locale was asked for', () => {
    expect(localizeOperand(0.1 + 0.2)).toBe(String(0.1 + 0.2));
    expect(localizeOperand('=SUM(A1,1.5)')).toBe('=SUM(A1,1.5)');
    expect(localizeOperand(1.5, tr)).toBe('1,5');
    expect(localizeOperand('=SUM(A1,1.5)', tr)).toBe('=SUM(A1;1,5)');
    expect(localizeOperand('1.5', tr)).toBe('1.5');
    expect(describeCondition({ type: 'cellValue', operator: 'greaterThan', value: 100 }, enExplicit)).toBe(
      'greater than 100'
    );
  });

  it('wraps every description in the pseudo locale', () => {
    const pseudo = new Localization(EN_US, pseudoStrings(), true);
    expect(describeCondition({ type: 'blanks' }, pseudo)).toBe('⟦blank⟧');
    expect(describeCondition({ type: 'date', period: 'today' }, pseudo)).toBe('⟦dated ⟦today⟧⟧');
  });
});

describe('ConditionalFormatEvaluator localization', () => {
  const rules: ConditionalFormatRule[] = [
    { id: 'a', range: column(5), condition: { type: 'cellValue', operator: 'greaterThan', value: 2.5 } },
    {
      id: 'b',
      range: column(5),
      condition: { type: 'colorScale', min: { type: 'min', color: '#ffffff' }, max: { type: 'max', color: '#000000' } },
    },
    { id: 'c', range: column(5), condition: { type: 'dataBar' } },
    { id: 'd', range: column(5), condition: { type: 'iconSet', icons: 'arrows3' } },
    {
      id: 'e',
      range: column(5),
      label: 'trend',
      condition: { type: 'iconSet', icons: 'symbols3', labels: ['low', 'mid', 'high'] },
    },
  ];

  it('announces English by default, and the localisation it is given', () => {
    const evaluator = new ConditionalFormatEvaluator(sourceOf([0, 1, 2, 3, 4]));
    expect(evaluator.localization).toMatchObject({ explicit: false, tag: DEFAULT_LOCALIZATION.tag });
    expect(evaluator.localization.strings.conditional).toBe(DEFAULT_LOCALIZATION.strings.conditional);
    evaluator.setRules(rules);
    expect(evaluator.resultFor(3, 0)?.labels).toEqual(['greater than 2.5', 'color scale 75%', 'data bar 75%', 'up arrow']);

    const turkish = new ConditionalFormatEvaluator(sourceOf([0, 1, 2, 3, 4]), { localization: tr });
    turkish.setRules(rules);
    expect(turkish.resultFor(3, 0)?.labels).toEqual([
      '2,5 değerinden büyük',
      'renk ölçeği %75',
      'veri çubuğu %75',
      'yukarı ok',
    ]);
  });

  it('drops its cached results when the localisation changes', () => {
    const evaluator = new ConditionalFormatEvaluator(sourceOf([0, 1, 2, 3, 4]));
    evaluator.setRules(rules);
    const english = evaluator.resultFor(0, 0);
    expect(english?.labels).toEqual(['color scale 0%', 'data bar 0%', 'down arrow']);
    evaluator.localization = tr;
    expect(evaluator.resultFor(0, 0)?.labels).toEqual(['renk ölçeği %0', 'veri çubuğu %0', 'aşağı ok']);
    evaluator.localization = DEFAULT_LOCALIZATION;
    expect(evaluator.resultFor(0, 0)).toEqual(english);
  });

  it('keeps labels the rule author wrote', () => {
    const evaluator = new ConditionalFormatEvaluator(sourceOf([0, 1, 2, 3, 4]), {
      localization: new Localization(EN_US, pseudoStrings(), true),
    });
    evaluator.setRules([rules[4]]);
    expect(evaluator.resultFor(4, 0)?.labels).toEqual(['⟦trend: high⟧']);
    expect(evaluator.resultFor(4, 0)?.icon?.label).toBe('high');
    expect(enStrings.conditional.labeledIcon).toBe('{label}: {icon}');
  });
});
