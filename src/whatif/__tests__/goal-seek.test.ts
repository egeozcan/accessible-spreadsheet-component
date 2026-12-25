// @vitest-environment node
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { type GoalSeekStep, goalSeek, goalSeekAsync } from '../goal-seek.js';

const env = (globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env ?? {};
const options = { numRuns: Number(env.FC_RUNS ?? 500), seed: Number(env.FC_SEED ?? 20261224) };

describe('goal seek', () => {
  it('solves a straight line in a few steps, neatly', () => {
    expect(goalSeek({ f: (x) => 3 * x + 7, goal: 22, start: 0 })).toEqual({ found: true, x: 5, value: 22, steps: expect.any(Number) });
    expect(goalSeek({ f: (x) => 3 * x + 7, goal: 22, start: 0 }).steps).toBeLessThan(8);
    expect(goalSeek({ f: (x) => x * 1e6 - 1e12, goal: 0, start: 1 }).x).toBe(1e6);
  });

  it('is done at once where the goal is met already', () => {
    expect(goalSeek({ f: (x) => x * x, goal: 9, start: 3 })).toEqual({ found: true, x: 3, value: 9, steps: 1 });
  });

  it('finds the interest rate of a loan', () => {
    const payment = (rate: number) => (rate <= -1 ? null : rate === 0 ? 10000 / 60 : (10000 * rate) / (1 - (1 + rate) ** -60));
    const { found, x, value } = goalSeek({ f: payment, goal: 200, start: 0.1 });
    expect(found).toBe(true);
    expect(x).toBeCloseTo(0.0061834, 6);
    expect(value).toBeCloseTo(200, 6);
  });

  it('takes the solution near the start', () => {
    const f = (x: number) => x * x;
    expect(goalSeek({ f, goal: 4, start: 1 }).x).toBeCloseTo(2, 9);
    expect(goalSeek({ f, goal: 4, start: -1 }).x).toBeCloseTo(-2, 9);
  });

  it('works past errors, and up to where they begin', () => {
    expect(goalSeek({ f: (x) => (x > 0 ? Math.log10(x) : null), goal: -5, start: 1 }).x).toBeCloseTo(1e-5, 12);
    // No number at the start itself, nor in a hole
    expect(goalSeek({ f: (x) => (x === 0 ? null : x + 1), goal: 3, start: 0 })).toMatchObject({ found: true, x: 2 });
    expect(goalSeek({ f: (x) => (Math.abs(x - 5) < 0.2 ? null : (x - 6) ** 3), goal: 0, start: 0 })).toMatchObject({ found: true });
    expect(goalSeek({ f: () => null, goal: 1, start: 7 })).toMatchObject({ found: false, x: 7, value: null });
    expect(goalSeek({ f: () => NaN, goal: 1, start: 7 })).toMatchObject({ found: false, value: null });
  });

  it('says how close it came when there is no solution', () => {
    // Never below 1
    const parabola = goalSeek({ f: (x) => x * x + 1, goal: 0, start: 3 });
    expect(parabola).toMatchObject({ found: false });
    expect(parabola.value).toBeLessThan(10);
    expect(goalSeek({ f: () => 5, goal: 6, start: 1 })).toMatchObject({ found: false, x: 1, value: 5, steps: 100 });
    // Jumps over the goal: 10 then 20
    const jump = goalSeek({ f: (x) => (x < 2 ? 10 : 20), goal: 14, start: 0 });
    expect(jump).toMatchObject({ found: false, value: 10 });
  });

  it('is not fooled by a pole', () => {
    // 1/(x-3) changes sign at 3 without being 0 there; 0.5 is at 5
    expect(goalSeek({ f: (x) => (x === 3 ? null : 1 / (x - 3)), goal: 0.5, start: 1 }).x).toBeCloseTo(5, 9);
  });

  it('solves steps when one of them is the goal', () => {
    expect(goalSeek({ f: (x) => Math.round(x), goal: 40, start: 1 })).toMatchObject({ found: true, value: 40 });
  });

  it('stops after the steps it is allowed', () => {
    let asked = 0;
    const result = goalSeek({ f: (x) => (asked++, Math.exp(x)), goal: -1, start: 0, maxSteps: 12 });
    expect(result).toMatchObject({ found: false, steps: 12 });
    expect(asked).toBe(12);
  });

  it('finds the goal of any function that only rises or only falls', () => {
    const size = fc.double({ min: 0.01, max: 1000, noNaN: true });
    const shape = fc.constantFrom<Array<(x: number) => number>>(
      ...([(x: number) => x, (x: number) => x ** 3, (x: number) => Math.sign(x) * Math.sqrt(Math.abs(x)), Math.atan, (x: number) => (x < 0 ? x : x * 20), (x: number) => Math.exp(x / 3), Math.sinh] as never[])
    ) as unknown as fc.Arbitrary<(x: number) => number>;
    const place = fc.double({ min: -20, max: 20, noNaN: true }).map((x) => (Math.abs(x) < 1e-6 ? 0 : x));
    fc.assert(
      fc.property(shape, size, fc.boolean(), place, place, place, (g, scale, falls, shift, solution, start) => {
        const f = (x: number) => (falls ? -1 : 1) * scale * g(x - shift);
        const goal = f(solution);
        fc.pre(goal === 0 || Math.abs(goal) > 1e-9);
        const { found, x, value, steps } = goalSeek({ f, goal, start });
        expect(steps).toBeLessThanOrEqual(100);
        const near = Math.max(Math.abs(goal), Math.abs(f(start) - goal));
        // Where the function is so steep that the next numbers are too far apart, it is as close as numbers get
        const next = 2 * Number.EPSILON * Math.max(Math.abs(x), Math.abs(shift));
        fc.pre(Math.abs(f(x + next) - f(x - next)) < 1e-10 * near + 1e-12);
        expect(found).toBe(true);
        expect(Math.abs(value! - goal)).toBeLessThanOrEqual(1e-9 * near + 1e-12);
      }),
      options
    );
  });
});

describe('goal seek beside other work', () => {
  const problem = { f: (x: number) => x ** 3, goal: 27, start: 1 };

  it('gives the same, pausing now and then', async () => {
    const seen: GoalSeekStep[] = [];
    let pauses = 0;
    const result = await goalSeekAsync(problem, { pause: async () => void pauses++, onStep: (s) => seen.push(s), slice: 0 });
    expect(result).toEqual(goalSeek(problem));
    expect(seen.length).toBe(result!.steps);
    expect(pauses).toBe(result!.steps);
  });

  it('can be cancelled', async () => {
    let steps = 0;
    expect(await goalSeekAsync(problem, { pause: async () => undefined, onStep: () => steps++, cancelled: () => steps >= 3 })).toBe(null);
    expect(steps).toBe(3);
  });
});
