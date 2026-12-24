/**
 * Goal seek: the number for which a function of one number has a wanted
 * value. It knows nothing of cells. Around the present number it looks for
 * two between which the function passes the goal, and then closes in with
 * Brent's method, which needs no slope and always keeps the two.
 */

/** How often the function is asked at most, unless the problem says. */
export const GOAL_SEEK_STEPS = 100;

export interface GoalSeekProblem {
  /** The function; null where it has no number (an error, text) */
  f: (x: number) => number | null;
  /** The value wanted */
  goal: number;
  /** Where to start: the solution found is one near it */
  start: number;
  /** Most times `f` is asked. Default 100 */
  maxSteps?: number;
  /** How near to the goal is there, relative to the size of the numbers. Default 1e-9 */
  tolerance?: number;
}

export interface GoalSeekResult {
  found: boolean;
  /** The solution or, when none was found, the number that came closest */
  x: number;
  /** What `f` gives for `x`; null when it gave no number at all */
  value: number | null;
  /** How often `f` was asked */
  steps: number;
}

/** A number that was tried. */
export interface GoalSeekStep {
  steps: number;
  x: number;
  value: number | null;
}

interface Point {
  x: number;
  /** Distance from the goal, with its sign */
  g: number;
}

/** One way from the start. */
interface Side {
  direction: 1 | -1;
  /** The last number tried */
  x: number;
  step: number;
  /** The furthest point of the function found */
  last: Point;
  /** Whether what was tried since had no number: it is crossing a gap */
  gap: boolean;
  /** Where the function has no number any more, to be approached */
  end: number | null;
}

const EPSILON = Number.EPSILON;
/** How often a straight line through the last two points is followed */
const MAX_SECANTS = 12;
/** How far from the start numbers are looked for when it has none */
const MAX_START_TRIES = 40;

class StepsUsedUp extends Error {}

/** The search, one asking of `f` per step. `goalSeek()` and `goalSeekAsync()` run it. */
export function* goalSeekSteps(problem: GoalSeekProblem): Generator<GoalSeekStep, GoalSeekResult, void> {
  const { f, goal, start, maxSteps = GOAL_SEEK_STEPS, tolerance = 1e-9 } = problem;
  let steps = 0;
  let best: Point | null = null;
  /** The size of the numbers near the start, for goals at or near 0 */
  let size = Math.abs(goal);
  const close = goal === 0 ? tolerance / 1000 : Math.abs(goal) * tolerance;

  function* ask(x: number): Generator<GoalSeekStep, Point | null, void> {
    if (steps >= maxSteps) throw new StepsUsedUp();
    steps++;
    const given = Number.isFinite(x) ? f(x) : null;
    const value = given !== null && Number.isFinite(given) ? given : null;
    yield { steps, x, value };
    if (value === null) return null;
    const point = { x, g: value - goal };
    if (!best || Math.abs(point.g) < Math.abs(best.g)) best = point;
    return point;
  }
  const there = (point: Point): boolean => Math.abs(point.g) <= close;
  /** Rounding can keep the function from the goal by a little */
  const nearly = (point: Point): boolean => there(point) || Math.abs(point.g) <= tolerance * size;

  /** Close in on the goal between two points on either side of it; null when the function jumps over it. */
  function* between(from: Point, to: Point): Generator<GoalSeekStep, Point | null, void> {
    let [a, b] = [from, to];
    if (Math.abs(a.g) < Math.abs(b.g)) [a, b] = [b, a];
    let c = a;
    let before = c;
    let halved = true;
    while (!there(b)) {
      const tiny = 2 * EPSILON * Math.abs(b.x) + Number.MIN_VALUE;
      const middle = b.x + (a.x - b.x) / 2;
      if (Math.abs(a.x - b.x) <= 2 * tiny || middle === a.x || middle === b.x) break;
      let x: number;
      if (a.g !== c.g && b.g !== c.g) {
        x = (a.x * b.g * c.g) / ((a.g - b.g) * (a.g - c.g)) + (b.x * a.g * c.g) / ((b.g - a.g) * (b.g - c.g)) + (c.x * a.g * b.g) / ((c.g - a.g) * (c.g - b.g));
      } else {
        x = b.x - (b.g * (b.x - a.x)) / (b.g - a.g);
      }
      const quarter = (3 * a.x + b.x) / 4;
      const gain = Math.abs(halved ? b.x - c.x : c.x - before.x);
      halved = !(x > Math.min(quarter, b.x) && x < Math.max(quarter, b.x)) || Math.abs(x - b.x) >= gain / 2 || gain < tiny;
      if (halved) x = middle;
      let next = yield* ask(x);
      // No number there: another place between the two will do
      for (const share of [0.5, 0.25, 0.75, 0.1, 0.9]) {
        if (next) break;
        halved = true;
        next = yield* ask(a.x + (b.x - a.x) * share);
      }
      if (!next) return null;
      before = c;
      c = b;
      if (a.g > 0 !== next.g > 0) b = next;
      else a = next;
      if (Math.abs(a.g) < Math.abs(b.g)) [a, b] = [b, a];
    }
    return nearly(b) ? b : null;
  }

  function* search(): Generator<GoalSeekStep, Point | null, void> {
    let first = yield* ask(start);
    for (let i = 0, step = nearby(start); !first && i < MAX_START_TRIES; i++, step *= 2) {
      first = (yield* ask(start + step)) ?? (yield* ask(start - step));
    }
    if (!first) return null;
    if (there(first)) return first;
    size = Math.max(size, Math.abs(first.g));
    const step = nearby(first.x);

    // Most models are nearly straight lines
    let [a, b]: [Point, Point | null] = [first, (yield* ask(first.x + step)) ?? (yield* ask(first.x - step))];
    for (let i = 0; b && i < MAX_SECANTS; i++) {
      if (there(b)) return b;
      if (a.g > 0 !== b.g > 0) {
        const found = yield* between(a, b);
        if (found) return found;
        break;
      }
      if (a.g === b.g) break;
      const next: Point | null = yield* ask(b.x - (b.g * (b.x - a.x)) / (b.g - a.g));
      if (next && a.g > 0 === next.g > 0 && Math.abs(next.g) >= Math.abs(b.g)) break;
      [a, b] = [b, next];
    }

    // Otherwise further and further out, both ways
    const sides: Side[] = [1, -1].map((direction) => ({ direction: direction as 1 | -1, x: first!.x, step, last: first!, gap: false, end: null }));
    for (let stuck = false; !stuck; ) {
      stuck = true;
      for (const side of [...sides]) {
        const { last, end, direction } = side;
        const x = end === null ? side.x + direction * side.step : last.x + (end - last.x) / 2;
        if (x === last.x || x === end || !Number.isFinite(x)) continue;
        stuck = false;
        const next = yield* ask(x);
        if (end === null) {
          side.x = x;
          side.step *= 2;
        }
        if (!next) {
          // It goes up to somewhere before there, and may go on after a gap
          if (end === null && !side.gap) sides.push({ ...side, gap: true });
          if (!side.gap) side.end = x;
          continue;
        }
        side.gap = false;
        side.last = next;
        if (there(next)) return next;
        if (last.g > 0 !== next.g > 0) {
          const found = yield* between(last, next);
          if (found) return found;
        }
      }
    }
    return null;
  }

  let found: Point | null = null;
  try {
    found = yield* search();
    // 5 rather than 4.999999999997, when that is as good
    const round = found && neat(found.x, start);
    if (found && round !== found.x) {
      const rounded = yield* ask(round!);
      if (rounded && (there(rounded) || Math.abs(rounded.g) <= Math.abs(found.g))) found = rounded;
    }
  } catch (e) {
    if (!(e instanceof StepsUsedUp)) throw e;
    if (best && nearly(best)) found ??= best;
  }
  const result = found ?? (best as Point | null);
  return { found: found !== null, x: result?.x ?? start, value: result ? result.g + goal : null, steps };
}

/** A first step from a number that changes it a little, whatever its size. */
function nearby(x: number): number {
  return Math.abs(x) < 1e-9 ? 0.01 : Math.abs(x) * 0.01;
}

/** A number rounded to 12 digits, counted from the first one of the larger of the two: 3e-15 is 0 beside 10. */
function neat(x: number, beside: number): number {
  const size = Math.max(Math.abs(x), Math.abs(beside));
  const decimals = 12 - Math.ceil(Math.log10(size));
  // `+ 0`: not -0
  return (decimals >= 0 && decimals <= 100 ? Number(x.toFixed(decimals)) : Number(x.toPrecision(12))) + 0;
}

/** Search in one go. */
export function goalSeek(problem: GoalSeekProblem): GoalSeekResult {
  const steps = goalSeekSteps(problem);
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
  }
}

export interface GoalSeekDriver {
  /** Let others run (a timer, an animation frame): called about every `slice` ms */
  pause: () => Promise<void>;
  /** Told of every step */
  onStep?: (step: GoalSeekStep) => void;
  /** Asked before every step: whether to stop */
  cancelled?: () => boolean;
  /** How long to work at a time, in ms. Default 20 */
  slice?: number;
}

/**
 * Search while others get to run. Null when it was cancelled. What `f`
 * reads must not change meanwhile: cancel when it does.
 */
export async function goalSeekAsync(problem: GoalSeekProblem, driver: GoalSeekDriver): Promise<GoalSeekResult | null> {
  const { pause, onStep, cancelled, slice = 20 } = driver;
  const steps = goalSeekSteps(problem);
  let since = Date.now();
  for (;;) {
    if (cancelled?.()) return null;
    const next = steps.next();
    if (next.done) return next.value;
    onStep?.(next.value);
    if (Date.now() - since < slice) continue;
    await pause();
    since = Date.now();
  }
}
