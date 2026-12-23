/**
 * Co-editing undo/redo helpers for `<y11n-spreadsheet>`: stale-checking cell,
 * width and rule batches against co-editors' writes, restoring destroyed cells
 * over a replayed structural step, and transforming local history over remote
 * structure changes and sorts.
 */
import {
  type CellCoord,
  type CellData,
  type CellFormat,
  type ConditionalFormatRule,
  type GridData,
  type SelectionRange,
  cellKey,
  formatsEqual,
  keepsEmptyCell,
  parseKey,
} from '../types.js';
import type { CellWrite } from '../collab/operation-types.js';
import type { Localization } from '../i18n/messages.js';
import { cloneCell, storedCell } from '../utils/cells.js';
import { adjustRulesForStructureChange, conditionalRulesEqual } from '../utils/conditional-format.js';
import { jsonClone } from '../utils/json.js';
import { type StructureChange, adjustFormulaForStructureChange, shiftIndex } from '../utils/references.js';
import { filterAfterStructureChange } from '../utils/structure.js';
import type {
  CellDelta,
  CommandBatch,
  FilterState,
  SelectionSnapshot,
  StructureCellDelta,
  WidthDelta,
} from './state-types.js';

export interface StaleSummary {
  cells: number;
  who?: string;
}

/** Formats equal, an empty format counting as none. */
function sameFormat(a: CellFormat | undefined, b: CellFormat | undefined): boolean {
  const x = a && Object.keys(a).length > 0 ? a : undefined;
  const y = b && Object.keys(b).length > 0 ? b : undefined;
  return formatsEqual(x, y);
}

/**
 * The part of a cell, width or rule batch that undo (or redo) may still write:
 * each field only where it still holds what the batch left there, so a change
 * someone made since is never overwritten. Null when nothing is left.
 */
export function staleCheckedBatch(
  batch: CommandBatch,
  step: 'undo' | 'redo',
  data: GridData,
  currentWidths: Map<number, number>,
  currentRules: readonly ConditionalFormatRule[],
  writers: Map<string, string> | undefined
): { batch: CommandBatch | null; stale: StaleSummary } {
  const expect = step === 'undo' ? 'after' : 'before';
  const expectFormat = step === 'undo' ? 'formatAfter' : 'formatBefore';
  const stale: StaleSummary = { cells: 0 };
  const noteStale = (key: string) => {
    stale.cells++;
    stale.who ??= writers?.get(key);
  };
  const deltas: CellDelta[] = [];
  for (const delta of batch.deltas) {
    const cell = data.get(delta.id);
    const writesValue = delta.before !== delta.after;
    const writesFormat = 'formatAfter' in delta || 'formatBefore' in delta;
    const valueFresh = !writesValue || (cell?.rawValue ?? '') === delta[expect];
    const formatFresh = !writesFormat || sameFormat(cell?.format, delta[expectFormat]);
    if (!valueFresh || !formatFresh) noteStale(delta.id);
    const keepValue = writesValue && valueFresh;
    const keepFormat = writesFormat && formatFresh;
    if (!keepValue && !keepFormat) continue;
    const kept: CellDelta = keepValue
      ? { id: delta.id, before: delta.before, after: delta.after }
      : { id: delta.id, before: cell?.rawValue ?? '', after: cell?.rawValue ?? '' };
    if (keepFormat) {
      if ('formatBefore' in delta) kept.formatBefore = delta.formatBefore;
      if ('formatAfter' in delta) kept.formatAfter = delta.formatAfter;
    }
    deltas.push(kept);
  }
  let widths: WidthDelta[] | undefined;
  if (batch.widths) {
    widths = batch.widths.filter((d) => {
      const fresh = (currentWidths.get(d.col) ?? null) === d[expect];
      if (!fresh) noteStale(`w:${d.col}`);
      return fresh;
    });
  }
  let conditional = batch.conditional;
  // By value: undoing a command writes them back as a new list
  if (conditional && !conditionalRulesEqual(conditional[expect], currentRules)) {
    noteStale('cf');
    conditional = undefined;
  }
  const nothing = deltas.length === 0 && !(widths && widths.length > 0) && !conditional && !batch.filter;
  if (nothing) return { batch: null, stale };
  const kept: CommandBatch = { ...batch, deltas };
  if (batch.widths) {
    if (widths!.length > 0) kept.widths = widths;
    else delete kept.widths;
  }
  if (conditional) kept.conditional = conditional;
  else delete kept.conditional;
  if (!kept.widths && !kept.conditional && !kept.filter && deltas.length === 0) return { batch: null, stale };
  return { batch: kept, stale };
}

/** What to say when undo or redo left out cells others changed since. */
export function formatStaleMessage(
  step: 'undo' | 'redo',
  stale: StaleSummary,
  nothing: boolean,
  l10n: Localization
): string {
  const c = l10n.strings.collab;
  const who = stale.who;
  if (nothing) {
    if (step === 'undo') return who ? l10n.t(c.nothingUndoneBy, { who }) : l10n.t(c.nothingUndone);
    return who ? l10n.t(c.nothingRedoneBy, { who }) : l10n.t(c.nothingRedone);
  }
  const count = stale.cells;
  if (step === 'undo') return who ? l10n.t(c.partlyUndoneBy, { who, count }) : l10n.t(c.partlyUndone, { count });
  return who ? l10n.t(c.partlyRedoneBy, { who, count }) : l10n.t(c.partlyRedone, { count });
}

/**
 * Put back, in a fresh structure or sort batch (`cells`), the cells an earlier
 * change replaced (`recorded`), each field only where the cell still holds what
 * the change left. Appends the resulting cell writes to `writes`.
 */
export function restoreOverCells(
  cells: StructureCellDelta[],
  recorded: StructureCellDelta[],
  data: GridData,
  writes: CellWrite[],
  now: (row: number, col: number, before: CellData) => { key: string; raw: string } | null
): void {
  const byId = new Map(cells.map((c) => [c.id, c]));
  for (const delta of recorded) {
    const before = delta.before;
    if (!before) continue;
    const { row, col } = parseKey(delta.id);
    const where = now(row, col, before);
    const current = where ? storedCell(data.get(where.key)) : undefined;
    const restoreValue = !where || (current?.rawValue ?? '') === where.raw;
    const restoreFormat = !where || sameFormat(current?.format, before.format);
    if (!restoreValue && !restoreFormat) continue;
    let entry = byId.get(delta.id);
    if (!entry) {
      const here = storedCell(data.get(delta.id));
      entry = { id: delta.id, before: here && cloneCell(here), after: here && cloneCell(here) };
    }
    const base = entry.after;
    let next: CellData | undefined;
    if (!where) {
      next = cloneCell(before);
    } else {
      next = base ? cloneCell(base) : { rawValue: '', displayValue: '', type: 'text' };
      if (restoreValue) next.rawValue = before.rawValue;
      if (restoreFormat) {
        if (before.format && Object.keys(before.format).length > 0) next.format = { ...before.format };
        else delete next.format;
      }
      if (next.rawValue === '' && !keepsEmptyCell(next)) next = undefined;
    }
    const write: CellWrite = { key: delta.id };
    if ((base?.rawValue ?? '') !== (next?.rawValue ?? '')) write.value = next?.rawValue ?? '';
    if (!sameFormat(base?.format, next?.format)) write.format = next?.format ? jsonClone(next.format) : null;
    if (write.value === undefined && write.format === undefined) continue;
    entry.after = next;
    if (!byId.has(delta.id)) {
      byId.set(delta.id, entry);
      cells.push(entry);
    }
    writes.push(write);
  }
}

/** A cell, width or rule batch of the changed sheet, moved with its cells (null when nothing is left). */
export function transformBatchOverRemote(
  batch: CommandBatch,
  sheetName: string,
  sheetRows: number,
  sheetCols: number,
  over: { change: StructureChange } | { sort: { targets: number[]; order: number[]; range: SelectionRange } },
  rulesBefore: readonly ConditionalFormatRule[],
  rulesAfter: readonly ConditionalFormatRule[],
  shiftFormula: (raw: string, dRow: number, dCol: number) => string
): CommandBatch | null {
  const out: CommandBatch = { ...batch };
  if ('sort' in over) {
    const to = new Map<number, number>();
    over.sort.order.forEach((src, i) => to.set(src, over.sort.targets[i]));
    const { start, end } = over.sort.range;
    out.deltas = batch.deltas.map((d) => {
      const { row, col } = parseKey(d.id);
      const target = col >= start.col && col <= end.col ? to.get(row) : undefined;
      if (target === undefined || target === row) return d;
      const shift = (raw: string) => shiftFormula(raw, target - row, 0);
      return { ...d, id: cellKey(target, col), before: shift(d.before), after: shift(d.after) };
    });
    return out;
  }
  const { change } = over;
  const isRow = change.axis === 'row';
  const rewrite = (raw: string) => adjustFormulaForStructureChange(raw, change, { formulaSheet: sheetName });
  out.deltas = batch.deltas.flatMap((d) => {
    const { row, col } = parseKey(d.id);
    const p = shiftIndex(isRow ? row : col, change);
    if (p === null) return [];
    return [{ ...d, id: isRow ? cellKey(p, col) : cellKey(row, p), before: rewrite(d.before), after: rewrite(d.after) }];
  });
  if (batch.widths) {
    out.widths = !isRow
      ? batch.widths.flatMap((w) => {
          const col = shiftIndex(w.col, change);
          return col === null ? [] : [{ ...w, col }];
        })
      : batch.widths;
  }
  if (batch.conditional) {
    const move = (rules: readonly ConditionalFormatRule[]) =>
      rules === rulesBefore ? rulesAfter : adjustRulesForStructureChange(rules, change, sheetName);
    out.conditional = { before: move(batch.conditional.before), after: move(batch.conditional.after) };
  }
  if (batch.filter) {
    const move = (f: FilterState | null) => (f ? filterAfterStructureChange(f, change) : null);
    out.filter = { before: move(batch.filter.before), after: move(batch.filter.after) };
  }
  const at = (c: CellCoord): CellCoord => {
    const p = shiftIndex(isRow ? c.row : c.col, change) ?? change.index;
    const size = isRow ? sheetRows : sheetCols;
    const q = Math.max(0, Math.min(p, size - 1));
    return isRow ? { row: q, col: c.col } : { row: c.row, col: q };
  };
  const moveSelection = (s: SelectionSnapshot): SelectionSnapshot => ({
    anchor: at(s.anchor),
    head: at(s.head),
    active: s.active && at(s.active),
  });
  out.selectionBefore = moveSelection(batch.selectionBefore);
  out.selectionAfter = moveSelection(batch.selectionAfter);
  const empty = out.deltas.length === 0 && !(out.widths && out.widths.length > 0) && !out.conditional && !out.filter;
  return empty ? null : out;
}

/** A batch of another sheet, its formulas that refer to `changedSheet` rewritten for a row/column change there. */
export function rewriteBatchFormulas(
  batch: CommandBatch,
  ownSheetName: string | undefined,
  changedSheet: string,
  change: StructureChange
): CommandBatch {
  if (batch.structure || batch.sort || batch.deltas.length === 0) return batch;
  let changed = false;
  const rewrite = (raw: string) => {
    if (!raw.startsWith('=') || !raw.includes('!')) return raw;
    const next = adjustFormulaForStructureChange(raw, change, { formulaSheet: ownSheetName, changedSheet });
    if (next !== raw) changed = true;
    return next;
  };
  const deltas = batch.deltas.map((d) => ({ ...d, before: rewrite(d.before), after: rewrite(d.after) }));
  return changed ? { ...batch, deltas } : batch;
}
