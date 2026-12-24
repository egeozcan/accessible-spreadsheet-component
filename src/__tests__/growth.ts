import { expect } from 'vitest';

/** Below this, in ms, a time says more about the machine than about the code */
const NOISE = 30;

/**
 * That something takes about four times as long with four times as much:
 * what takes the square of it takes sixteen times as long. The best of three
 * each, so that a busy machine is not taken for a slow program.
 */
export function expectLinear(run: (n: number) => void, n = 20_000): void {
  const best = (size: number) =>
    Math.min(
      ...Array.from({ length: 3 }, () => {
        const start = performance.now();
        run(size);
        return performance.now() - start;
      })
    );
  best(n);
  const [short, long] = [best(n), best(4 * n)];
  expect(long, `${long.toFixed(0)} ms for ${4 * n}, ${short.toFixed(0)} ms for ${n}`).toBeLessThan(10 * short + NOISE);
}
