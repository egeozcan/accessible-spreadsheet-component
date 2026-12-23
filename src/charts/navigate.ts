/** Moving through the points of a chart with the keyboard, over all the data and not over what is drawn. */
import type { ChartData } from './data.js';

export interface PointAt {
  series: number;
  point: number;
}

/** The next series (of those shown) up or down; the ends stay. */
function otherSeries(shown: readonly number[], series: number, by: 1 | -1): number {
  const at = shown.indexOf(series);
  return shown[Math.max(0, Math.min(shown.length - 1, at + by))] ?? series;
}

/** The highest or lowest point of a series; null without numbers. */
export function extremeOf(values: ReadonlyArray<number | null>, kind: 'high' | 'low'): number | null {
  let best: number | null = null;
  values.forEach((v, i) => {
    if (v !== null && (best === null || (kind === 'high' ? v > values[best]! : v < values[best]!))) best = i;
  });
  return best;
}

/**
 * Where a key goes from a point, or null for a key that doesn't move.
 * Gaps are visited: that a value is missing is something to know.
 */
export function movePoint(at: PointAt, key: string, data: ChartData, shown: readonly number[]): PointAt | null {
  const count = data.categories.length;
  const go = (point: number): PointAt => ({ ...at, point: Math.max(0, Math.min(count - 1, point)) });
  const page = Math.max(1, Math.round(count / 10));
  switch (key) {
    case 'ArrowRight':
      return go(at.point + 1);
    case 'ArrowLeft':
      return go(at.point - 1);
    case 'ArrowUp':
      return { ...at, series: otherSeries(shown, at.series, -1) };
    case 'ArrowDown':
      return { ...at, series: otherSeries(shown, at.series, 1) };
    case 'Home':
      return go(0);
    case 'End':
      return go(count - 1);
    case 'PageUp':
      return go(at.point - page);
    case 'PageDown':
      return go(at.point + page);
    case 'h':
    case 'H':
    case 'l':
    case 'L': {
      const point = extremeOf(data.series[at.series]?.values ?? [], key.toLowerCase() === 'h' ? 'high' : 'low');
      return point === null ? at : go(point);
    }
    default:
      return null;
  }
}
