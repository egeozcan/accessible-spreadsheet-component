import { expect } from 'vitest';

/** Below this, in ms, a time says more about the machine than about the code */
const NOISE = 50;
/** How much longer the second text is */
const TIMES = 8;

/**
 * That something takes about eight times as long with eight times as much:
 * what takes the square of it takes 64 times as long. The best of three each,
 * so that a busy machine is not taken for a slow program.
 */
export function expectLinear(run: (n: number) => void, n = 10_000): void {
  const best = (size: number) =>
    Math.min(
      ...Array.from({ length: 3 }, () => {
        const start = performance.now();
        run(size);
        return performance.now() - start;
      })
    );
  best(n);
  const [short, long] = [best(n), best(TIMES * n)];
  expect(long, `${long.toFixed(0)} ms for ${TIMES * n}, ${short.toFixed(0)} ms for ${n}`).toBeLessThan(3 * TIMES * short + NOISE);
}
