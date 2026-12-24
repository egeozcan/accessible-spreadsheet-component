/**
 * Text being typed for a cell (in the editor or the formula bar) while the
 * rows or columns of the workbook move: it is what a write waiting to be made
 * is to a co-editing session, and moves like one.
 */
import { type SortOperation, type StructureOperation, type TransformContext, transformOperation } from '../collab/operations.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { canonicalizeFormula, localizeFormula } from '../utils/formula-locale.js';

export interface OpenText {
  /** Id of the sheet of the cell it is typed for */
  sheet: string;
  key: string;
  text: string;
  /** Places in the text: where the reference being picked starts and ends */
  marks: number[];
  /** Nothing is typed yet: the caret is in the formula bar */
  untouched?: boolean;
}

/**
 * The text and its cell after a row or column change or a sort, with the
 * references in a formula rewritten as those of a stored one are. Null when
 * its cell is gone.
 */
export function moveOpenText(open: OpenText, over: StructureOperation | SortOperation, names: TransformContext, locale: LocaleDefinition | null): OpenText | null {
  const { sheet, key } = open;
  const written = (text: string) => {
    const value = locale ? canonicalizeFormula(text, locale).text : text;
    const moved = transformOperation({ type: 'setCells', sheet, cells: [{ key, value }] }, over, names);
    if (moved?.type !== 'setCells') return null;
    const [cell] = moved.cells;
    // As typed where no reference moves
    return { key: cell.key, text: cell.value === value ? text : locale ? localizeFormula(cell.value!, locale) : cell.value! };
  };
  const moved = written(open.text);
  if (!moved) return null;
  const { text } = moved;
  const marks = text === open.text ? open.marks : open.marks.map((mark) => Math.min(written(open.text.slice(0, mark))!.text.length, text.length));
  return { sheet, key: moved.key, text, marks };
}
