// @vitest-environment node
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import type { CellCoord, ScenarioCell, SheetScenario } from '../../types.js';
import { normalizeObjects } from '../../objects/collection.js';
import type { NormalizeContext } from '../../objects/kind.js';
import { DEFAULT_WORKBOOK_LIMITS, workbookValidators } from '../../engine/workbook.js';
import { addScenario, changeScenario, removeScenario, showScenario } from '../commands.js';
import { SCENARIOS, cellList, scenarioCellsIn, scenarioNameProblem, scenarioSummary } from '../scenarios.js';
import { summaryCells } from '../summary-sheet.js';
import { area, at, testBook } from './helpers.js';

const scenario = (id: string, name: string, cells: Record<string, string>, comment?: string): SheetScenario => ({
  id,
  name,
  ...(comment ? { comment } : {}),
  cells: Object.entries(cells).map(([ref, value]) => ({ cell: at(ref), value })),
});

function normalize(input: unknown): { problems: string[]; object: SheetScenario | null } {
  const problems: string[] = [];
  const problem = (path: string, message: string) => void problems.push(`${path}: ${message}`);
  const ctx: NormalizeContext = { path: 's', rows: 10, cols: 5, formulaLength: 100, problem, check: workbookValidators(DEFAULT_WORKBOOK_LIMITS, problem) };
  const object = SCENARIOS.normalize(input, ctx);
  return { problems, object };
}

const BEST = scenario('best', 'Best case', { B1: '0.02', B2: '=B1*2' }, 'If all goes well');

describe('the scenario kind', () => {
  it('takes a stored scenario as it is, without what it does not know', () => {
    expect(normalize(JSON.parse(JSON.stringify(BEST)))).toEqual({ problems: [], object: BEST });
    expect(normalize({ ...BEST, comment: '', extra: 1 }).object).toEqual({ id: 'best', name: 'Best case', cells: BEST.cells });
  });

  it.each([
    ['not an object', null, 's: must be an object'],
    ['no name', { ...BEST, name: undefined }, 's.name: must be text'],
    ['a blank name', { ...BEST, name: ' ' }, 's.name: must not be blank'],
    ['a bad id', { ...BEST, id: 'a b' }, 's.id: must be 1 to 64 letters, digits, _ or -'],
    ['no cells', { ...BEST, cells: [] }, 's.cells: must be a list of 1 to 32 cells'],
    ['too many cells', { ...BEST, cells: Array.from({ length: 33 }, (_, i) => ({ cell: { row: i % 10, col: Math.floor(i / 10) }, value: '1' })) }, 's.cells: must be a list of 1 to 32 cells'],
    ['a cell twice', { ...BEST, cells: [BEST.cells[0], BEST.cells[0]] }, 's.cells[1].cell: is in the scenario twice'],
    ['a cell outside', { ...BEST, cells: [{ cell: { row: 10, col: 0 }, value: '1' }] }, 's.cells[0].cell: must be a cell of the sheet'],
    ['a cell that is none', { ...BEST, cells: ['A1'] }, 's.cells[0]: must be an object'],
    ['a value that is no text', { ...BEST, cells: [{ cell: { row: 1, col: 0 }, value: 5 }] }, 's.cells[0].value: must be text'],
  ])('refuses %s', (_, input, problem) => {
    expect(normalize(input)).toEqual({ problems: [problem], object: null });
  });

  it('is read as a list like the others', () => {
    const problems: string[] = [];
    const problem = (path: string, message: string) => void problems.push(`${path}: ${message}`);
    const ctx: NormalizeContext = { path: 's', rows: 10, cols: 5, formulaLength: 100, problem, check: workbookValidators(DEFAULT_WORKBOOK_LIMITS, problem) };
    expect(normalizeObjects(SCENARIOS, [{ ...BEST, id: 'z' }, BEST], ctx, 10).map((s) => s.id)).toEqual(['best', 'z']);
    expect(problems).toEqual([]);
  });

  it('follows its cells and what its formulas refer to', () => {
    const insert = SCENARIOS.adjust(BEST, { axis: 'row', kind: 'insert', index: 1, count: 2 }, 'Main')!;
    expect(insert.cells).toEqual([{ cell: at('B1'), value: '0.02' }, { cell: at('B4'), value: '=B1*2' }]);
    const above = SCENARIOS.adjust(BEST, { axis: 'row', kind: 'insert', index: 0, count: 1 }, 'Main')!;
    expect(above.cells).toEqual([{ cell: at('B2'), value: '0.02' }, { cell: at('B3'), value: '=B2*2' }]);
    const without = SCENARIOS.adjust(BEST, { axis: 'row', kind: 'delete', index: 0, count: 1 }, 'Main')!;
    expect(without.cells).toEqual([{ cell: at('B1'), value: '=#REF!*2' }]);
    expect(SCENARIOS.adjust(BEST, { axis: 'col', kind: 'delete', index: 1, count: 1 }, 'Main')).toBe(null);
    expect(SCENARIOS.adjust(BEST, { axis: 'col', kind: 'insert', index: 3, count: 1 }, 'Main')).toBe(BEST);
  });

  it('keeps the cells that fit, and rewrites only formulas', () => {
    expect(SCENARIOS.fit(BEST, 5, 5)).toBe(BEST);
    expect(SCENARIOS.fit(BEST, 1, 5)!.cells).toEqual([BEST.cells[0]]);
    expect(SCENARIOS.fit(BEST, 5, 1)).toBe(null);
    expect(SCENARIOS.mapFormulas(BEST, (f) => f)).toBe(BEST);
    const seen: unknown[] = [];
    expect(SCENARIOS.mapFormulas(BEST, (f, cell) => (seen.push(f, cell), '=1')).cells[1].value).toBe('=1');
    expect(seen).toEqual(['=B1*2', at('B2')]);
  });

  it('is unique in its cells and valid after any changes of rows and columns', () => {
    const change = fc.record({ axis: fc.constantFrom('row' as const, 'col' as const), kind: fc.constantFrom('insert' as const, 'delete' as const), index: fc.nat(9), count: fc.integer({ min: 1, max: 4 }) });
    const cells = fc.uniqueArray(fc.record({ cell: fc.record({ row: fc.nat(9), col: fc.nat(4) }), value: fc.constantFrom('1', '', '=A3+C5', 'x') }), { minLength: 1, maxLength: 32, selector: (c: ScenarioCell) => `${c.cell.row}:${c.cell.col}` });
    fc.assert(
      fc.property(cells, fc.array(change, { maxLength: 5 }), (list, changes) => {
        let now: SheetScenario | null = { id: 'x', name: 'X', cells: list };
        for (const c of changes) now = now && SCENARIOS.adjust(now, c, 'Main');
        now = now && SCENARIOS.fit(now, 10, 5);
        if (now) expect(normalize(now)).toEqual({ problems: [], object: now });
      }),
      { seed: 20261224 }
    );
  });
});

describe('names and cells for a new scenario', () => {
  it('says what is wrong with a name', () => {
    expect(scenarioNameProblem('Worst case', [BEST])).toBe(null);
    expect(scenarioNameProblem('  ', [BEST])).toBe('empty');
    expect(scenarioNameProblem(' best CASE', [BEST])).toBe('taken');
    expect(scenarioNameProblem('x'.repeat(256), [])).toBe('too-long');
  });

  it('takes the cells of a selection as they are, each once', () => {
    const sheet = testBook({ B1: '5', B2: '=B1' }).view.sheet('main')!;
    expect(scenarioCellsIn(sheet, [area('B1:B3'), area('B1')])).toEqual([
      { cell: at('B1'), value: '5' },
      { cell: at('B2'), value: '=B1' },
      { cell: at('B3'), value: '' },
    ]);
    expect(scenarioCellsIn(sheet, [area('A1:B16')])).toHaveLength(32);
    expect(scenarioCellsIn(sheet, [area('A1:B16'), area('C1')])).toBe(null);
  });
});

describe('scenario commands', () => {
  it('adds, changes, shows and removes', () => {
    const book = testBook({ B1: '0.05', B2: '7', B4: '=B1+B2' });
    book.apply(addScenario(book.view, 'main', BEST).plan(book.view));
    expect(book.scenarios()).toEqual([BEST]);

    book.apply(changeScenario('main', 'best', (s) => ({ ...s, name: 'Better case' })).plan(book.view));
    expect(book.scenarios()).toEqual([{ ...BEST, name: 'Better case' }]);
    expect(changeScenario('main', 'best', (s) => s).plan(book.view)).toBe(null);

    expect(showScenario('main', 'best').plan(book.view)).toEqual([{ type: 'setCells', sheet: 'main', cells: [{ key: '0:1', value: '0.02' }, { key: '1:1', value: '=B1*2' }] }]);
    book.apply(showScenario('main', 'best').plan(book.view));
    expect(book.engine.cellValue('3:1', 'Main')).toBeCloseTo(0.06, 12);
    expect(showScenario('main', 'best').plan(book.view)).toBe(null);

    book.apply(removeScenario('main', 'best').plan(book.view));
    expect(book.scenarios()).toEqual([]);
    for (const command of [removeScenario('main', 'best'), showScenario('main', 'best'), changeScenario('main', 'best', (s) => s), showScenario('gone', 'best')]) {
      expect(command.plan(book.view)).toBe(null);
    }
  });

  it('adds what follows rows and columns inserted meanwhile', () => {
    const book = testBook({});
    const command = addScenario(book.view, 'main', scenario('s', 'S', { B2: "=A1+'Other sheet'!A1" }));
    const own = command.follow!('main', { axis: 'row', kind: 'insert', index: 0, count: 1 })!;
    expect(own.plan(book.view)).toMatchObject([{ object: { cells: [{ cell: at('B3'), value: "=A2+'Other sheet'!A1" }] } }]);
    const other = own.follow!('other', { axis: 'row', kind: 'insert', index: 0, count: 1 })!;
    expect(other.plan(book.view)).toMatchObject([{ object: { cells: [{ cell: at('B3'), value: "=A2+'Other sheet'!A2" }] } }]);
    expect(own.follow!('main', { axis: 'col', kind: 'delete', index: 1, count: 1 })).toBe(null);
  });

  it('keeps to the most a sheet may have', () => {
    const book = testBook({});
    for (let i = 0; i < SCENARIOS.limit; i++) book.apply(addScenario(book.view, 'main', { ...BEST, id: `s${i}` }).plan(book.view));
    expect(addScenario(book.view, 'main', BEST).plan(book.view)).toBe(null);
    expect(addScenario(book.view, 'main', { ...BEST, id: 's3', name: 'Again' }).plan(book.view)).not.toBe(null);
  });
});

describe('scenario summary', () => {
  const LABELS = { title: 'Scenario summary', currentValues: 'Current values', comment: 'Comment', changingCells: 'Changing cells', resultCells: 'Result cells' };

  it('compares every scenario with the sheet as it is', () => {
    const { engine } = testBook({ B1: '10', B2: '3', B3: 'x', B4: '=B1*B2', B5: '=1/B2' });
    const key = ({ row, col }: CellCoord) => ({ key: `${row}:${col}`, sheet: 'Main' });
    const rows = scenarioSummary({
      scenarios: [scenario('a', 'More', { B2: '5' }, 'as planned'), scenario('b', 'None', { B1: '=B2+1', B2: '0' })],
      results: [at('B4'), at('B5')],
      labels: LABELS,
      evaluate: (values, cells) => engine.evaluateWith(values.map(({ cell, value }) => ({ ...key(cell), rawValue: value })), cells.map(key)),
      nameOf: ({ row }) => (row === 3 ? 'Total' : undefined),
    });
    expect(rows.map((r) => [r.kind, ...r.cells])).toEqual([
      ['title', 'Scenario summary'],
      ['header', '', 'Current values', 'More', 'None'],
      ['comment', 'Comment', '', 'as planned', ''],
      ['section', 'Changing cells'],
      ['input', 'B1', 10, 10, 1],
      ['input', 'B2', 3, 5, 0],
      ['section', 'Result cells'],
      ['result', 'Total', 30, 50, 0],
      ['result', 'B5', 1 / 3, 0.2, { error: '#DIV/0!' }],
    ]);
    expect(rows[7].cell).toEqual(at('B4'));
    expect(engine.cellValue('3:1', 'Main')).toBe(30);
  });

  it('leaves out what there is nothing of', () => {
    const rows = scenarioSummary({ scenarios: [scenario('a', 'A', { B2: '5' })], results: [], labels: LABELS, evaluate: (_, cells) => cells.map(() => 1) });
    expect(rows.map((r) => r.kind)).toEqual(['title', 'header', 'section', 'input']);
  });
});

describe('cells as text', () => {
  const list = (...refs: string[]) => cellList(refs.map(at));

  it('joins neighbours into ranges', () => {
    expect(list('B2')).toBe('B2');
    expect(list('B2', 'B3', 'B4', 'D1')).toBe('B2:B4, D1');
    expect(list('B2', 'C2', 'B3', 'C3')).toBe('B2:C3');
    expect(list('B4', 'B2', 'C9')).toBe('B4, B2, C9');
  });

  it('names the same cells in the same order when it is read again', () => {
    const cell = fc.record({ row: fc.nat(4), col: fc.nat(3) });
    fc.assert(
      fc.property(fc.uniqueArray(cell, { selector: ({ row, col }) => `${row}:${col}`, minLength: 1, maxLength: 12 }), (cells) => {
        const { view } = testBook({});
        const read = scenarioCellsIn(view.sheet('main')!, cellList(cells).split(', ').map(area))!.map((c) => c.cell);
        const key = (c: CellCoord) => `${c.row}:${c.col}`;
        expect(new Set(read.map(key))).toEqual(new Set(cells.map(key)));
        expect(read).toHaveLength(cells.length);
      })
    );
  });
});

describe('a summary as cells', () => {
  it('writes values that read back as they are, with the format of the cell compared', () => {
    const percent = { type: 'percent' as const, decimals: 0 };
    const cells = summaryCells(
      [
        { kind: 'title', cells: ['Summary'] },
        { kind: 'header', cells: ['', 'Now', '2025'] },
        { kind: 'input', cells: ['B2', 0.05, null], cell: at('B2') },
        { kind: 'result', cells: ['B4', { error: '#DIV/0!' }, { rows: 1, cols: 2, values: [1, 'x'] }], cell: at('B4') },
      ],
      (cell) => (cell.row === 1 ? percent : null)
    );
    expect(cells).toEqual([
      { key: '0:0', value: 'Summary', format: { bold: true, fontSize: 16 } },
      { key: '1:1', value: 'Now', format: { bold: true, textAlign: 'right' } },
      { key: '1:2', value: '="2025"', format: { bold: true, textAlign: 'right' } },
      { key: '2:0', value: 'B2' },
      { key: '2:1', value: '0.05', format: { numberFormat: percent } },
      { key: '3:0', value: 'B4' },
      { key: '3:1', value: '#DIV/0!' },
      { key: '3:2', value: '={{1,"x"}}' },
    ]);
  });
});
