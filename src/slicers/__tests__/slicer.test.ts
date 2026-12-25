import { describe, expect, it } from 'vitest';
import type { SheetSlicer } from '../../types.js';
import { testContext } from '../../objects/__tests__/context.js';
import { renameColumnInFormula, renameTableInFormula, structsToReferences } from '../../tables/rewrite.js';
import { SLICERS } from '../slicer.js';

const anchor = { row: 2, col: 5, dx: 4, dy: 6, width: 192, height: 240 };
const slicer: SheetSlicer = { id: 's', source: { table: 't1' }, field: '=Sales[Region]', anchor, columns: 1, sort: 'ascending' };

describe('stored slicers', () => {
  it('get their defaults and are checked', () => {
    const ctx = testContext();
    expect(SLICERS.normalize({ id: 's', source: { table: 't1' }, field: '=Sales[Region]', anchor }, ctx)).toEqual(slicer);
    const pivot = { ...slicer, source: { pivot: 'p1', sheet: 's1' }, field: '=Data!$B$1', title: 'Area', columns: 3, sort: 'descending' as const };
    expect(SLICERS.normalize(pivot, ctx)).toEqual(pivot);
    expect(ctx.problems).toEqual([]);
  });

  it.each([
    [{ source: {} }, 'source'],
    [{ source: { pivot: 'p1' } }, 'source'],
    [{ source: { table: 't1', pivot: 'p1', sheet: 's1' } }, 'source'],
    [{ field: 'Region' }, 'field'],
    [{ columns: 0 }, 'columns'],
    [{ columns: 1.5 }, 'columns'],
    [{ anchor: { ...anchor, width: 10 } }, 'anchor.width'],
    [{ sort: 'up' }, 'sort'],
  ])('refuse %j', (more, path) => {
    const ctx = testContext();
    expect(SLICERS.normalize({ ...slicer, ...more }, ctx)).toBeNull();
    expect(ctx.problems.join()).toContain(`o.${path}`);
  });

  it('follow renamed tables and columns, and keep naming a table that became plain cells', () => {
    const map = (f: (formula: string) => string) => SLICERS.mapFormulas(slicer, f).field;
    expect(map((f) => renameTableInFormula(f, 'Sales', 'Orders'))).toBe('=Orders[Region]');
    expect(map((f) => renameColumnInFormula(f, 'Sales', 'Region', 'Area', false))).toBe('=Sales[Area]');
    const was = { name: 'Sales', sheetName: 'S', range: { start: { row: 0, col: 0 }, end: { row: 3, col: 0 } }, totalsRow: false, columns: ['Region'] };
    expect(structsToReferences(slicer.field, was, null)).not.toContain('[');
    expect(SLICERS.mapFormulas(slicer, (f) => structsToReferences(f, was, null))).toBe(slicer);
  });

  it('move with their cell, and stay when it is deleted', () => {
    const pivot = { ...slicer, source: { pivot: 'p1', sheet: 's1' }, field: '=S!$B$5' };
    const down = SLICERS.adjust(pivot, { axis: 'row', kind: 'insert', index: 0, count: 1 }, 'S')!;
    expect(down.anchor.row).toBe(3);
    expect(down.field).toBe('=S!$B$6');
    expect(SLICERS.adjust(slicer, { axis: 'row', kind: 'delete', index: 1, count: 3 }, 'S')!.anchor).toEqual({ ...anchor, row: 0, dy: 0 });
    expect(SLICERS.fit(slicer, 2, 9)!.anchor).toMatchObject({ row: 1, col: 5 });
  });
});
