import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { Progressive } from '../progressive.js';

let frames: Array<() => void> = [];
beforeEach(() => {
  frames = [];
  vi.stubGlobal('requestAnimationFrame', (f: () => void) => frames.push(f));
});
afterEach(() => vi.unstubAllGlobals());

function work(size: number, valid = () => true) {
  const said: string[] = [];
  const progressive = new Progressive({
    size,
    chunk: 2,
    valid,
    apply: (from, to) => void said.push(`${from}-${to}`),
    end: (made) => void said.push(made ? 'made' : 'given up'),
  });
  return { said, progressive };
}

describe('work done over several frames', () => {
  it('does one chunk per frame, and ends with the last one', async () => {
    const { said, progressive } = work(5);
    expect(said).toEqual(['0-2']);
    frames.shift()!();
    frames.shift()!();
    expect(said).toEqual(['0-2', '2-4', '4-5', 'made']);
    expect(frames).toEqual([]);
    await progressive.done;
  });

  it('is finished at once when something has to come after it, and only once', async () => {
    const { said, progressive } = work(5);
    progressive.finish();
    progressive.finish();
    frames.shift()!();
    expect(said).toEqual(['0-2', '2-5', 'made']);
    await progressive.done;
  });

  it('is given up when what it was for is gone', async () => {
    let there = true;
    const { said, progressive } = work(5, () => there);
    there = false;
    progressive.finish();
    expect(said).toEqual(['0-2', 'given up']);
    await progressive.done;
  });
});
