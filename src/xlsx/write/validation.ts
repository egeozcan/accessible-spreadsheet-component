/**
 * Writes data validation. Every rule goes into the part of the sheet that
 * all programs read, also one that looks at another sheet: Excel 2010 and
 * later, openpyxl and LibreOffice take it there.
 */
import type { CellCoord, SelectionRange, SheetValidation } from '../../types.js';
import { parseFormula } from '../../engine/parser.js';
import { isSingleCell } from '../../merges/merge.js';
import { rangeWithout } from '../../objects/collection.js';
import { RangeIndex } from '../../objects/range-index.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { quoteDelimitedField } from '../../utils/delimited.js';
import { formulaShifter } from '../../utils/references.js';
import { placeOfRanges } from '../memo.js';
import { type AttributeValues, element } from '../xml.js';
import { LISTS, MAX_FORMULA, MAX_TEXT, MAX_TITLE } from '../validation.js';
import { COST, WORK } from '../budget.js';
import type { SheetWriting } from './sheet.js';
import { firstCell } from '../rules.js';
import { namesTables, ruleWriter } from './rules.js';
import { encodeXString, textElement } from './xml.js';

/** Functions a list may come from: they give cells, not values */
const REFERENCES = new Set(['INDIRECT', 'OFFSET', 'INDEX', 'CHOOSE', 'IF', 'IFS', 'SWITCH', 'XLOOKUP']);

/** Whether a list's formula stands for cells: Excel takes nothing else. */
function givesCells(formula: string): boolean {
  try {
    const node = parseFormula(formula.slice(1));
    const at = node.t === 'unary' && node.op === '#' ? node.x : node;
    return ['ref', 'name', 'struct'].includes(at.t) || (at.t === 'bin' && at.op === ':') || (at.t === 'call' && REFERENCES.has(at.name));
  } catch {
    return false;
  }
}

/** Ranges asked before all others */
const LARGEST = 8;

/** The cells of each rule that no rule before it has: Excel allows one for each cell, and the first is the one that counts. */
async function ownRanges(rules: readonly SheetValidation[], target: SheetWriting): Promise<SelectionRange[][]> {
  const { pace } = target.book;
  const all = rules.flatMap((rule) => rule.ranges);
  target.spend(all.length * COST.item);
  const index = new RangeIndex(all, true);
  let at = 0;
  /** Often one of these has all of a range, and the many small ones need not be looked at */
  let largest: SelectionRange[] = [];
  const out: SelectionRange[][] = [];
  await pace.each(rules, async ({ ranges }) => {
    const own: SelectionRange[] = [];
    await pace.each(ranges, async (range) => {
      const taken: SelectionRange[] = [];
      const covers = (other: SelectionRange) => rangeWithout(range, other).length === 0;
      let rest = largest.some(covers) ? [] : [range];
      if (rest.length > 0) index.forEachIn(range, (i) => {
        // One that covers all of it is enough
        if (covers(all[i])) rest = [];
        taken.push(all[i]);
        return rest.length > 0;
      });
      pace.step(2 * taken.length);
      for (const cut of taken) {
        if (rest.length === 0) break;
        if (pace.step(rest.length)) await pace.pause();
        rest = rest.flatMap((part) => rangeWithout(part, cut));
      }
      // What others cover together cuts nothing more off the rest
      if (rest.length > 0) {
        index.add(at);
        largest = [...largest, range].sort((a, b) => areaOf([b]) - areaOf([a])).slice(0, LARGEST);
      }
      at++;
      target.spend(rest.length * COST.range);
      // Bound: counted
      for (const part of rest) own.push(part);
    }, WORK.cell);
    out.push(own);
  });
  return out;
}

const areaOf = (ranges: readonly SelectionRange[]) => ranges.reduce((sum, { start, end }) => sum + (end.row - start.row + 1) * (end.col - start.col + 1), 0);

/** Cut a range so that its first cell has a formula wherever any of it has: `has` tells where references stay on the sheet. */
function workable(range: SelectionRange, has: (cell: CellCoord) => boolean): SelectionRange[] {
  const { start, end } = range;
  if (isSingleCell(range) || has(start) || !has(end)) return [range];
  // Where only the rows matter only they are cut, so that a hundred columns don't become a hundred ranges
  const byRow = has({ row: end.row, col: start.col });
  const byCol = has({ row: start.row, col: end.col });
  const [rows, cols] = [end.row - start.row, end.col - start.col];
  const [row, col] = [start.row + (rows >> 1), start.col + (cols >> 1)];
  const halves = (byRow && !byCol) || (byRow === byCol && rows > cols) ? [{ start, end: { row, col: end.col } }, { start: { row: row + 1, col: start.col }, end }] : [{ start, end: { row: end.row, col } }, { start: { row: start.row, col: col + 1 }, end }];
  return halves.flatMap((half) => workable(half, has));
}

export async function writeValidations(target: SheetWriting): Promise<void> {
  const rules = target.sheet.validations ?? [];
  if (rules.length === 0) return;
  const write = ruleWriter(target);
  const { pace } = target.book;
  const lists = await ownRanges(rules, target);
  let xml = '';
  let count = 0;
  const put = (id: string, attrs: AttributeValues, ranges: readonly SelectionRange[], content: string) => {
    target.placed('validations', id, placeOfRanges(ranges));
    pace.step(ranges.length);
    xml += target.text(element('dataValidation', { ...attrs, sqref: ranges.map(rangeToA1).join(' ') }, content));
    count++;
  };

  await pace.each(rules, async (rule, i) => {
    const ranges = lists[i];
    const { type, operator, ignoreBlank, dropdown, prompt, error, values } = rule;
    const first = rule.ranges[0].start;
    const formulas = [rule.formula1, rule.formula2].filter((f): f is string => f !== undefined);
    // Rules before it have all of its cells
    if (ranges.length === 0) return target.add('validations', first);
    let simplified = areaOf(ranges) < areaOf(rule.ranges);
    const cut = (text: string | undefined, max: number): string | undefined => {
      if (text === undefined) return undefined;
      if (text.length > max) simplified = true;
      return encodeXString(text.slice(0, max));
    };
    const attrs: AttributeValues = {
      type: type === 'any' ? undefined : type,
      errorStyle: error && error.style !== 'stop' ? error.style : undefined,
      operator,
      allowBlank: ignoreBlank === false ? undefined : true,
      showDropDown: dropdown === false || undefined,
      showInputMessage: prompt ? true : undefined,
      showErrorMessage: type === 'any' ? undefined : true,
      errorTitle: cut(error?.title, MAX_TITLE),
      error: cut(error?.text, MAX_TEXT),
      promptTitle: cut(prompt?.title, MAX_TITLE),
      prompt: cut(prompt?.text, MAX_TEXT),
    };

    if (values) {
      const list = listXml(values);
      if (!list) return target.add('validations', first);
      if (list.changed) simplified = true;
      put(rule.id, attrs, ranges, list.xml);
    } else {
      if (type === 'list' && !givesCells(formulas[0])) return target.add('validations', first);
      const length = formulas.reduce((sum, f) => sum + f.length, 0);
      const shifted = formulas.map(formulaShifter);
      /** The formulas written for another cell; null when the file can't have them */
      const at = (cell: CellCoord): string | null => {
        let out = '';
        // Bound: two
        for (const [n, shift] of shifted.entries()) {
          const text = write(shift(cell.row - first.row, cell.col - first.col), type === 'list')?.text;
          if (text === undefined || text.length > MAX_FORMULA) return null;
          out += textElement(`formula${n + 1}`, encodeXString(text));
        }
        return out;
      };
      // Files write formulas for the first cell of all ranges together. Where that is too far up or left for them, each range is a rule
      const top = firstCell(ranges);
      const has = (cell: CellCoord) => {
        pace.step(WORK.cell + WORK.move * length);
        return shifted.every((shift, n) => formulas[n].includes('#REF!') || !shift(cell.row - first.row, cell.col - first.col).includes('#REF!'));
      };
      let { id } = rule;
      const parts: Array<[CellCoord, SelectionRange[]]> = has(top) ? [[top, ranges]] : [];
      if (parts.length === 0) {
        await pace.each(ranges, (range) => {
          // Bound: twice for each time a range can be cut in half
          for (const r of workable(range, has)) parts.push([r.start, [r]]);
        });
      }
      let refused = false;
      await pace.each(parts, ([cell, part]) => {
        const content = refused ? null : at(cell);
        if (content === null) {
          refused = true;
          return;
        }
        // Of a rule that became several, the first is it
        put(id, attrs, part, content);
        id = '';
      });
      if (refused) return target.add('validations', first);
    }
    if (simplified) target.add('validation-details', first);
    if (formulas.some(namesTables)) target.add('fixed-sources', first);
  });
  if (count > 0) target.element('dataValidations', element('dataValidations', { count }, xml));
}

/** A list of values as the text it is in files; null when it is too long. */
function listXml(values: readonly string[]): { xml: string; changed: boolean } | null {
  const joined = values.join(',');
  if (joined.length > MAX_FORMULA) return null;
  const text = textElement('formula1', encodeXString(`"${joined.replace(/"/g, () => '""')}"`));
  // Excel takes spaces around values and values without any text away
  const changed = values.some((v) => v.trim() !== v || v === '');
  if (!values.some((v) => v.includes(','))) return { xml: text, changed };
  const quoted = textElement('x12ac:list', encodeXString(values.map((v) => quoteDelimitedField(v)).join(',')));
  return {
    xml:
      `<mc:AlternateContent xmlns:x12ac="${LISTS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
      `<mc:Choice Requires="x12ac">${quoted}</mc:Choice><mc:Fallback>${text}</mc:Fallback></mc:AlternateContent>`,
    changed,
  };
}
