/** The drawing of a sparkline, in a box of 100 by 24 that is stretched to its cell. */
import type { SheetSparkline } from '../types.js';

export const SPARK_BOX = { width: 100, height: 24 };
const PAD = 3;

export interface SparkDrawing {
  /** The line, or the bars above 0 */
  d: string;
  /** Bars below 0, drawn hollow so that they differ without colour */
  negative: string;
  /** Points that are marked: every one, or those alone between gaps */
  points: Array<{ x: number; y: number }>;
}

/** Lowest and highest of several rows of values. */
export function sparkRange(rows: ReadonlyArray<ReadonlyArray<number | null>>): { min: number; max: number } | null {
  let [min, max] = [Infinity, -Infinity];
  for (const values of rows) for (const v of values) if (v !== null) [min, max] = [Math.min(min, v), Math.max(max, v)];
  return min > max ? null : { min, max };
}

export function sparkline(values: ReadonlyArray<number | null>, type: SheetSparkline['type'], markers: boolean, range = sparkRange([values])): SparkDrawing {
  const out: SparkDrawing = { d: '', negative: '', points: [] };
  if (!range || values.length === 0) return out;
  const { width, height } = SPARK_BOX;
  const n = (v: number) => String(Math.round(v * 100) / 100);
  if (type === 'line') {
    const span = range.max - range.min;
    const x = (i: number) => PAD + (values.length === 1 ? 0.5 : i / (values.length - 1)) * (width - 2 * PAD);
    const y = (v: number) => (span === 0 ? height / 2 : height - PAD - ((v - range.min) / span) * (height - 2 * PAD));
    values.forEach((v, i) => {
      if (v === null) return;
      const [before, after] = [values[i - 1] ?? null, values[i + 1] ?? null];
      out.d += `${before === null ? 'M' : 'L'}${n(x(i))} ${n(y(v))}`;
      if (markers || (before === null && after === null)) out.points.push({ x: x(i), y: y(v) });
    });
    return out;
  }
  const win = type === 'winLoss';
  const [min, max] = win ? [-1, 1] : [Math.min(0, range.min), Math.max(0, range.max)];
  const span = max - min || 1;
  const y = (v: number) => height - 1 - ((v - min) / span) * (height - 2);
  const band = width / values.length;
  const half = Math.max(0.3, band * 0.36);
  values.forEach((v, i) => {
    if (v === null || v === 0) return;
    const size = win ? Math.sign(v) : v;
    const x = (i + 0.5) * band;
    const bar = `M${n(x - half)} ${n(y(0))}V${n(y(size))}H${n(x + half)}V${n(y(0))}Z`;
    if (v < 0) out.negative += bar;
    else out.d += bar;
  });
  return out;
}
