/** What a chart's type says of its series: of its own, since the Excel converter needs no more of a chart's geometry. */
import type { SheetChart } from '../types.js';

/** How a series is drawn. */
export function seriesKind(options: Pick<SheetChart, 'type' | 'series'>, index: number, count: number): 'column' | 'line' | 'area' {
  if (options.type === 'line' || options.type === 'area') return options.type;
  if (options.type !== 'combo') return 'column';
  return options.series?.[index]?.type ?? (index === count - 1 && count > 1 ? 'line' : 'column');
}

/** Whether it has slices instead of axes. */
export const isRound = (type: SheetChart['type']): boolean => type === 'pie' || type === 'doughnut';
