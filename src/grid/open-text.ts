/**
 * Text being typed for a cell (in the editor or the formula bar) while the
 * rows or columns of the workbook move: it is what a write waiting to be made
 * is to a co-editing session, and moves like one.
 */
import { type RenameSheetOperation, type SortOperation, type StructureOperation, type TransformContext, transformOperation } from '../collab/operations.js';
import type { LocaleDefinition } from '../locale/locale.js';
import { canonicalizeFormula } from '../utils/formula-locale.js';
import { moveTypedReferences } from '../utils/typed-references.js';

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
 * The text and its cell after a row or column change, a sort or a new name
 * for a sheet, with the references in a formula rewritten as those of a
 * stored one are: also in one that is only half typed, as far as it can be
 * read. Null when its cell is gone.
 */
export function moveOpenText(open: OpenText, over: StructureOperation | SortOperation | RenameSheetOperation, names: TransformContext, locale: LocaleDefinition | null): OpenText | null {
  const { sheet, key } = open;
  const written = (value: string) => {
    const moved = transformOperation({ type: 'setCells', sheet, cells: [{ key, value }] }, over, names);
    return moved?.type === 'setCells' ? moved.cells[0] : null;
  };
  const cell = written('');
  if (!cell) return null;
  const formula = locale ? canonicalizeFormula(open.text, locale).text : open.text;
  return { ...open, key: cell.key, ...moveTypedReferences(open.text, (reference) => written(reference)!.value!, open.marks, formula) };
}
