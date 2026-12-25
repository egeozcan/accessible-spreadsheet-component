/** Formulas of rules, conditional formats and validation, which files allow less in than cells. */
import { type TokenType, tokenizeFormula } from '../../engine/parser.js';
import { foldCase } from '../../engine/values.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { mapFormulaReferences } from '../../utils/references.js';
import { WORK } from '../budget.js';
import type { SheetWriting } from './sheet.js';
import { writeFormula } from './formulas.js';

/** Whether a formula goes by the names of tables, which rules of files can't. */
export function namesTables(formula: string): boolean {
  return has(formula, ['STRUCT']);
}

/** Whether a source is more than cells: a table, a name or what a formula gives. */
export function namesSource(source: string): boolean {
  return has(source, ['STRUCT', 'NAME', 'FUNC']);
}

function has(formula: string, types: readonly TokenType[]): boolean {
  try {
    return tokenizeFormula(formula.slice(1)).some((t) => types.includes(t.type));
  } catch {
    return false;
  }
}

export interface RuleFormula {
  text: string;
  /** It looks at another sheet */
  elsewhere: boolean;
}

/**
 * Writes the formulas of a sheet's rules as a file can have them: neither
 * tables nor arrays are allowed, so columns of tables become their cells.
 * Null when there is no way.
 *
 * @param spills - Whether `A1#` is allowed
 */
export function ruleWriter({ sheet, book }: SheetWriting): (formula: string, spills?: boolean) => RuleFormula | null {
  const cells = book.computed.chartCells(sheet.id);
  return (formula, spills = false) => {
    book.pace.step(WORK.cell + WORK.formula * formula.length);
    let plain = formula;
    let elsewhere = false;
    let tokens;
    try {
      tokens = tokenizeFormula(formula.slice(1));
    } catch {
      return null;
    }
    // Bound: the length of the formula, counted above
    for (let i = tokens.length - 1; i >= 0; i--) {
      if (tokens[i].type === 'LBRACE' || (tokens[i].type === 'HASH' && !spills)) return null;
      if (tokens[i].type !== 'STRUCT') continue;
      const start = tokens[i - 1]?.type === 'NAME' ? tokens[i - 1].start : tokens[i].start;
      const place = cells.referenceOf(`=${formula.slice(1 + start, 1 + tokens[i].end)}`);
      if (!place) return null;
      const range = rangeToA1(place).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
      plain = `${plain.slice(0, 1 + start)}'${place.sheet.replace(/'/g, () => "''")}'!${range}${plain.slice(1 + tokens[i].end)}`;
    }
    const local = mapFormulaReferences(plain, (ref, text) => {
      if (ref.sheet === undefined) return null;
      if (foldCase(ref.sheet) === foldCase(sheet.name)) return text.ref;
      elsewhere = true;
      return null;
    });
    const { text } = writeFormula(local, book.names, undefined, true);
    return text === null ? null : { text, elsewhere };
  };
}
