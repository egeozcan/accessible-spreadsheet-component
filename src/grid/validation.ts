import type { CellCoord, ValidationRule } from '../types.js';
import type { Localization } from '../i18n/messages.js';
import { localArrayItemText } from '../engine/display.js';
import { DEFAULT_WORKBOOK_LIMITS } from '../engine/workbook.js';
import { CANONICAL_NUMBER } from '../utils/input-parse.js';
import { literalFor } from '../utils/literal.js';

export type ChoiceRule = Extract<ValidationRule, { type: 'list' }> & {
  /** Text labels and the exact literals that will give those labels back. */
  literals: ReadonlyMap<string, string>;
  labelsByLiteral: ReadonlyMap<string, string>;
};
type NumberRule = Extract<ValidationRule, { type: 'number' }>;
export type InputRule = ChoiceRule | NumberRule;

function validCoord(coord: CellCoord): boolean {
  return Number.isSafeInteger(coord?.row) && coord.row >= 0 && Number.isSafeInteger(coord.col) && coord.col >= 0;
}

/** Validate the whole assignment before replacing any rules. Never expand a range to cells. */
export function prepareRules(rules: readonly ValidationRule[]): InputRule[] {
  return rules.map(rule => {
    const { start, end } = rule?.range ?? {};
    if (
      typeof rule?.sheet !== 'string' || !rule.sheet || !validCoord(start) || !validCoord(end) ||
      end.row < start.row || end.col < start.col
    ) {
      throw new RangeError('validationRules: expected a sheet id and a non-negative, ordered range');
    }
    if (rule.type === 'list') {
      if (!Array.isArray(rule.values) || !rule.values.length) {
        throw new RangeError('validationRules: a list needs at least one choice');
      }
      const literals = new Map<string, string>();
      const labelsByLiteral = new Map<string, string>();
      for (const value of rule.values) {
        if (typeof value !== 'string' || !value.trim()) {
          throw new RangeError('validationRules: choices must be non-blank strings');
        }
        const literal = literalFor(value, 'text');
        const limit = literal.startsWith('=') ? DEFAULT_WORKBOOK_LIMITS.formulaLength : DEFAULT_WORKBOOK_LIMITS.rawValueLength;
        if (literal.length > limit) {
          throw new RangeError(`validationRules: a stored choice may contain at most ${limit} characters`);
        }
        literals.set(value, literal);
        labelsByLiteral.set(literal, value);
      }
      return { ...rule, values: [...literals.keys()], literals, labelsByLiteral };
    }
    const { min, max } = rule;
    if (
      rule.type !== 'number' || (min === undefined && max === undefined) ||
      (min !== undefined && !Number.isFinite(min)) || (max !== undefined && !Number.isFinite(max)) ||
      (min !== undefined && max !== undefined && min > max)
    ) {
      throw new RangeError('validationRules: expected finite numeric limits with min <= max');
    }
    return { ...rule };
  });
}

/** A typed or externally pasted label is always text, even when it resembles a stored literal. */
export function choiceInput(rule: ChoiceRule, text: string): string {
  const literal = rule.literals.get(text);
  if (literal !== undefined) return literal;
  // Keep the original text for rejection unless it would pass as another choice.
  return rule.labelsByLiteral.has(text) ? literalFor(text, 'text') : text;
}

/** A numeric instruction is also the error message, written in the reader's locale. */
export function numberInstruction(rule: NumberRule, l10n: Localization): string {
  const { min, max } = rule;
  const text = l10n.strings.grid;
  const shown = (n: number) => localArrayItemText(n, l10n.locale);
  if (min === undefined) return l10n.t(text.validationMaximum, { max: shown(max!) });
  if (max === undefined) return l10n.t(text.validationMinimum, { min: shown(min) });
  return l10n.t(text.validationBetween, { min: shown(min), max: shown(max) });
}

/** Validate stored input, never a formula's calculated result. */
export function ruleError(rule: InputRule, value: string, l10n: Localization): string | null {
  if (rule.type === 'list') {
    if (rule.labelsByLiteral.has(value)) return null;
    return l10n.t(l10n.strings.grid.validationChoices, { values: rule.values.join(l10n.locale.listSeparator) });
  }
  const n = Number(value);
  const valid = CANONICAL_NUMBER.test(value.trim()) && Number.isFinite(n) &&
    (rule.min === undefined || n >= rule.min) && (rule.max === undefined || n <= rule.max);
  return valid ? null : numberInstruction(rule, l10n);
}
