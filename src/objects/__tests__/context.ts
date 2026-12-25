/** A `NormalizeContext` that collects the problems, for the tests of the kinds. */
import { DEFAULT_WORKBOOK_LIMITS, workbookValidators } from '../../engine/workbook.js';
import type { NormalizeContext } from '../kind.js';

export function testContext(rows = 100, cols = 26): NormalizeContext & { problems: string[] } {
  const problems: string[] = [];
  const problem = (path: string, message: string) => void problems.push(`${path}: ${message}`);
  return { path: 'o', rows, cols, formulaLength: 8192, problem, check: workbookValidators(DEFAULT_WORKBOOK_LIMITS, problem), problems };
}
