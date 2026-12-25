import { describe, expect, it } from 'vitest';
import type { SheetSlicer } from '../../types.js';
import { oneSheet, run, workbookView } from '../../objects/__tests__/view.js';
import { addSlicer, changeSlicer, removeSlicer } from '../commands.js';
import { SLICERS } from '../slicer.js';

const slicer = (id: string, row = 1): SheetSlicer => ({
  id,
  source: { table: 't' },
  field: '=T[City]',
  anchor: { row, col: 1, dx: 0, dy: 0, width: 192, height: 240 },
  columns: 1,
  sort: 'ascending',
});

describe('slicer commands', () => {
  const wb = oneSheet({ slicers: [slicer('a')] });

  it('add, change only what they touch, and remove', () => {
    const added = run(wb, addSlicer(workbookView(wb), 's', slicer('b', 3)));
    expect(added.sheets[0].slicers!.map((s) => s.id)).toEqual(['a', 'b']);
    const changed = run(added, changeSlicer('s', 'b', (s) => ({ ...s, columns: 2 })));
    expect(changed.sheets[0].slicers![1]).toEqual({ ...slicer('b', 3), columns: 2 });
    expect(run(changed, removeSlicer('s', 'b'))).toEqual(wb);
    expect(removeSlicer('s', 'b').plan(workbookView(wb))).toBeNull();
    expect(changeSlicer('s', 'a', (s) => s).plan(workbookView(wb))).toBeNull();
  });

  it('are refused when the sheet has as many as it may', () => {
    const full = oneSheet({ slicers: Array.from({ length: SLICERS.limit }, (_, i) => slicer(`s${i}`)) });
    expect(addSlicer(workbookView(full), 's', slicer('x')).plan(workbookView(full))).toBeNull();
  });

  it('follow rows inserted before they are made', () => {
    const moved = addSlicer(workbookView(wb), 's', slicer('b', 3)).follow!('s', { axis: 'row', kind: 'insert', index: 0, count: 2 })!;
    expect(run(wb, moved).sheets[0].slicers![1].anchor.row).toBe(5);
  });
});
