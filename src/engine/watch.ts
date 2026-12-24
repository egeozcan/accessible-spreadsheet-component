/**
 * What formulas do, counted in steps: something like the time it takes for a
 * part of a formula, 0.1 µs. The evaluator counts what it does itself, and
 * what a function is given (`callSteps()`). What a function does beyond that
 * it says with `tick()`: wherever a loop goes on for as long as the value of
 * an argument says, or goes over its values more than once. The engine that
 * computes then ends what goes past its deadline or its `maxSteps`, also in
 * the middle of a call. So no loop may take longer than about a second
 * without a `tick()`; `builtin-cost.test.ts` calls every function to see.
 */

/** Characters of a text that are gone through once in one step */
export const CHARS_PER_STEP = 100;

type Watch = (steps: number) => void;

let watch: Watch | null = null;

/** Say that so much was done, or is about to be. Throws when it is too much, or took too long. */
export function tick(steps = 1): void {
  if (watch !== null) watch(steps);
}

/** Make an engine the one that is told; returns the one before, to put back. */
export function swapWatch(next: Watch | null): Watch | null {
  const previous = watch;
  watch = next;
  return previous;
}
