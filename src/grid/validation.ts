import { type CellCoord, type CellValidator, type ValidationErrorDetail, type ValidationRule, parseKey } from '../types.js';
import type { Localization } from '../i18n/messages.js';
import { localArrayItemText } from '../engine/display.js';
import { CANONICAL_NUMBER } from '../utils/input-parse.js';
import { literalFor } from '../utils/literal.js';
import type { Command } from '../objects/command.js';
import type { Choices, InputProblem, InputWrite } from './objects-host.js';
import type { CellDelta } from './state-types.js';
import { exceededLimit } from './storable.js';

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
        const limit = exceededLimit(literal);
        if (limit !== null) {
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

/** What to say of a value that is too long to be stored, or null. */
export function lengthProblem(value: string, l10n: Localization): string | null {
  const limit = exceededLimit(value);
  if (limit === null) return null;
  const { formulaTooLong, textTooLong } = l10n.strings.grid;
  return l10n.t(value.startsWith('=') ? formulaTooLong : textTooLong, { max: limit.toLocaleString(l10n.locale.tag) });
}

/** What the check of entered values needs of the grid. */
export interface InputCheckHost {
  readonly l10n: Localization;
  /** Id of the sheet shown */
  readonly sheet: string;
  /** The host's `validateCell` */
  readonly validator: CellValidator | undefined;
  /** What the workbook's own rules say, and the lists they offer */
  readonly stored: {
    checkInput(writes: readonly InputWrite[], along: readonly Command[]): ReadonlyMap<string, InputProblem> | null;
    choices(cell: CellCoord): Choices | null;
  };
}

/** What a check left of a user's writes. */
export interface CheckedInput {
  passed: CellDelta[];
  errors: ValidationErrorDetail['errors'];
  /** Of those that passed, what breaks a rule that only warns or informs */
  kept: InputProblem[];
}

/**
 * The one check of what the user enters: its length, the host's rule for the cell
 * (`validationRules`), then the workbook's, then the host's `validateCell`.
 * A refusal wins over a warning, whoever refuses.
 */
export class InputCheck {
  private _rules: readonly InputRule[] = [];

  constructor(private readonly _host: InputCheckHost) {}

  /** Replace the host's rules. Returns whether one of them is a list. */
  setRules(rules: readonly ValidationRule[]): boolean {
    this._rules = prepareRules(rules);
    return this._rules.some((rule) => rule.type === 'list');
  }

  /** The host's rule for a cell: the first that has it. */
  ruleAt({ row, col }: CellCoord): InputRule | null {
    const { sheet } = this._host;
    return (
      this._rules.find(({ sheet: on, range: { start, end } }) => on === sheet && row >= start.row && row <= end.row && col >= start.col && col <= end.col) ?? null
    );
  }

  /** The values offered in a cell. */
  choicesAt(cell: CellCoord): Choices | null {
    const rule = this.ruleAt(cell);
    if (rule?.type !== 'list') return this._host.stored.choices(cell);
    return { rule, list: () => rule.values.map((label) => ({ label, rawValue: rule.literals.get(label)! })) };
  }

  /** What to say of a cell's rule: a number's limits, or `keys` that open its list. `offers`: whether it has one, where that is known. */
  hint(cell: CellCoord, keys: () => string, offers = this.choicesAt(cell) !== null): string {
    const rule = this.ruleAt(cell);
    const { l10n } = this._host;
    if (rule?.type === 'number') return numberInstruction(rule, l10n);
    return offers ? l10n.t(l10n.strings.grid.validationShortcut, { keys: keys() }) : '';
  }

  /** What is wrong with one value for a cell; null when nothing is. */
  problem(id: string, value: string): InputProblem | null {
    const { errors, problems } = this._check([{ id, before: '', after: value }], [], undefined);
    const problem = problems.get(id) ?? null;
    return errors.length > 0 && problem?.style !== 'stop' ? { style: 'stop', message: errors[0].message } : problem;
  }

  /** Check what a user's batch writes; `validated` is a cell that was already. */
  check(deltas: readonly CellDelta[], along: readonly Command[] = [], validated?: string): CheckedInput {
    const { passed, errors, problems } = this._check(deltas, along, validated);
    return { passed, errors, kept: passed.flatMap(({ id }) => problems.get(id) ?? []) };
  }

  private _check(deltas: readonly CellDelta[], along: readonly Command[], validated: string | undefined) {
    const { l10n, stored } = this._host;
    const checked = (d: CellDelta) => d.id !== validated && d.after !== '' && d.after !== d.before;
    const refused = new Map<CellDelta, string>();
    for (const d of deltas) {
      const tooLong = checked(d) ? lengthProblem(d.after, l10n) : null;
      if (tooLong) refused.set(d, tooLong);
      const rule = checked(d) && !tooLong ? this.ruleAt(parseKey(d.id)) : null;
      if (!rule) continue;
      // An internal copy or fill can bring a plain number such as 0012.
      // Formula-shaped values are already in storage form. Never encode them twice.
      if (rule.type === 'list' && !d.after.startsWith('=')) d.after = rule.literals.get(d.after) ?? d.after;
      const message = ruleError(rule, d.after, l10n);
      if (message) refused.set(d, message);
    }
    // The workbook's rules see all that is written at once: `=COUNTIF(A:A,A1)=1`
    const written = deltas.filter((d) => d.after !== d.before && !refused.has(d));
    const found = written.length > 0 ? stored.checkInput(written.map((d) => ({ key: d.id, rawValue: d.after })), along) : null;
    const problems = new Map<string, InputProblem>();
    for (const d of written) {
      if (!checked(d)) continue;
      const problem = found?.get(d.id);
      if (problem) problems.set(d.id, problem);
      const message = problem?.style === 'stop' ? problem.message : this._validatorError(d.id, d.after);
      if (message) refused.set(d, message);
    }
    return {
      passed: deltas.filter((d) => !refused.has(d)),
      errors: deltas.flatMap((d) => (refused.has(d) ? [{ cellId: d.id, value: d.after, message: refused.get(d)! }] : [])),
      problems,
    };
  }

  private _validatorError(cellId: string, value: string): string | null {
    const { validator, l10n } = this._host;
    if (!validator) return null;
    try {
      const result = validator(cellId, value);
      return typeof result === 'string' && result !== '' ? result : null;
    } catch (err) {
      console.error('y11n-spreadsheet: validateCell threw', err);
      return l10n.t(l10n.strings.grid.invalidValueFallback);
    }
  }
}

/** A problem in one go, with its title. */
export function problemText({ title, message }: InputProblem, l10n: Localization): string {
  return title ? l10n.t(l10n.strings.validation.titled, { title, text: message }) : message;
}
