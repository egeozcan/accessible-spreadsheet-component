/** Value axes: round steps that cover the data. */

export interface Scale {
  min: number;
  max: number;
  ticks: number[];
  /** Decimals its ticks need */
  decimals: number;
  /** 0 at `min`, 1 at `max` */
  at(value: number): number;
}

/** The next round step (1, 2, 2.5 or 5 times a power of ten) from a rough one. */
export function roundStep(rough: number): number {
  if (!(rough > 0) || !Number.isFinite(rough)) return 1;
  const power = 10 ** Math.floor(Math.log10(rough));
  const unit = rough / power;
  return (unit <= 1 ? 1 : unit <= 2 ? 2 : unit <= 2.5 ? 2.5 : unit <= 5 ? 5 : 10) * power;
}

function decimalsOf(step: number): number {
  for (let d = 0; d < 12; d++) {
    const whole = Math.round(step * 10 ** d);
    if (whole > 0 && Math.abs((step * 10 ** d) / whole - 1) < 1e-6) return d;
  }
  return 12;
}

/**
 * A scale for values from `low` to `high`. Bounds that are given are kept;
 * the others go to the next tick. `zero`: the axis includes 0 (bars, areas).
 */
export function valueScale(low: number, high: number, options: { min?: number; max?: number; zero?: boolean; count?: number } = {}): Scale {
  const { count = 5 } = options;
  let [lo, hi] = Number.isFinite(low) && Number.isFinite(high) ? [low, high] : [0, 1];
  // Values far from 0 but close together are better read without it, except where length is the message
  if (options.zero || (lo > 0 && lo < (hi - lo) * 5)) lo = Math.min(0, lo);
  if (options.zero || (hi < 0 && -hi < (hi - lo) * 5)) hi = Math.max(0, hi);
  lo = options.min ?? lo;
  hi = options.max ?? hi;
  if (lo >= hi) {
    const pad = Math.abs(lo) * 0.1 || 1;
    if (options.min === undefined) lo = options.zero && lo >= 0 ? Math.min(0, lo) : (options.max ?? lo) - pad;
    if (lo >= hi) hi = lo + (options.max === undefined ? pad : 0);
    // Both bounds were given for other data and leave nothing between them
    if (lo >= hi) hi = lo + pad;
  }
  // Far from 0, numbers are too far apart for finer steps
  const step = roundStep(Math.max((hi - lo) / Math.max(1, count), Math.max(Math.abs(lo), Math.abs(hi)) * 1e-12));
  const min = options.min ?? Math.floor(lo / step + 1e-9) * step;
  const max = options.max ?? Math.ceil(hi / step - 1e-9) * step;
  const decimals = decimalsOf(step);
  const clean = (v: number) => (decimals < 12 ? Number(v.toFixed(decimals)) : v) || 0;
  const ticks: number[] = [];
  for (let i = Math.ceil(min / step - 1e-9); i * step <= max + step * 1e-9 && ticks.length < 100; i++) ticks.push(clean(i * step));
  const [from, to] = [clean(min) > min && options.min !== undefined ? min : clean(min), options.max !== undefined ? max : clean(max)];
  const size = to - from || 1;
  return { min: from, max: to, ticks, decimals, at: (v) => (v - from) / size };
}

/** Least squares line through the points that are there; null with fewer than two. */
export function trendOf(x: ReadonlyArray<number | null>, y: ReadonlyArray<number | null>): { slope: number; intercept: number } | null {
  let n = 0;
  let mx = 0;
  let my = 0;
  for (let i = 0; i < y.length; i++) {
    if (x[i] === null || y[i] === null) continue;
    n++;
    mx += (x[i]! - mx) / n;
    my += (y[i]! - my) / n;
  }
  if (n < 2) return null;
  let xy = 0;
  let xx = 0;
  for (let i = 0; i < y.length; i++) {
    if (x[i] === null || y[i] === null) continue;
    xy += (x[i]! - mx) * (y[i]! - my);
    xx += (x[i]! - mx) ** 2;
  }
  if (xx === 0) return null;
  const slope = xy / xx;
  return { slope, intercept: my - slope * mx };
}
