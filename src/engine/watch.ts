/**
 * What formulas do, counted in steps: something like the time it takes for a
 * part of a formula, 0.1 µs. The evaluator counts what it does itself, and
 * what a function is given (`callSteps()`). What a function does beyond that
 * it says with `tick()`: wherever a loop goes on for as long as the value of
 * an argument says, or goes over its values more than once. The engine that
 * computes then ends what goes past its deadline or its `maxSteps`, also in
 * the middle of a call. So no loop may take longer than about a second
 * without a `tick()`; `builtin-cost.test.ts` calls every function to see.
 *
 * And what they take, in bytes, for `maxBytes`: the evaluator counts arrays
 * as long as a formula holds them (`FormulaEngine._live`). A function says
 * with `room()` what it is about to take beside its arguments and its result,
 * and with `keep()` what stays with a range after the call.
 */

/** Characters of a text that are gone through once in one step */
export const CHARS_PER_STEP = 100;

/** An engine that is told; each throws when it is too much, `steps` also when it took too long. */
export interface Watch {
  steps(steps: number): void;
  room(bytes: number): void;
  keep(bytes: number): void;
}

let watch: Watch | null = null;

/** Say that so much was done, or is about to be. Throws when it is too much, or took too long. */
export function tick(steps = 1): void {
  if (watch !== null) watch.steps(steps);
}

/** Say that so many bytes are about to be taken, until the call ends at the latest. Throws when they aren't there. */
export function room(bytes: number): void {
  if (watch !== null) watch.room(bytes);
}

/** Say that so many bytes stay with a range that may be read again. */
export function keep(bytes: number): void {
  if (watch !== null) watch.keep(bytes);
}

/** Make an engine the one that is told; returns the one before, to put back. */
export function swapWatch(next: Watch | null): Watch | null {
  const previous = watch;
  watch = next;
  return previous;
}
