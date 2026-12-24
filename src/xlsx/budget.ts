/**
 * What a file, or a workbook to write, may cost: memory and work, each
 * counted in one place for all of its parts.
 *
 * What goes wrong with a small file is always a product: something it says
 * once, repeated by a count it states cheaply. An archive of a few hundred kB
 * can hold many million elements; a rule of 8 kB can apply to a thousand
 * ranges on each of 64 sheets. Running out of memory can't be caught, and
 * work without an end can't be told from a crash. So whatever there can be
 * any number of, by the file alone, is counted where it is made or gone
 * through. Counts are estimates, but the same on every machine: a file is
 * read everywhere or nowhere.
 *
 * The products, and what is counted for each (the loops themselves go
 * through `Pace`; a source test, `loops.test.ts`, finds those that don't):
 *
 * | what is repeated          | how often              | counted                                      |
 * | ------------------------- | ---------------------- | -------------------------------------------- |
 * | XML tags, texts           | the unpacked size      | each tag a step; each element kept its size  |
 * | cells                     | rows x columns         | `CELL`; how many also by `WorkbookLimits`    |
 * | a cell's formula          | cells                  | each character, read or moved                |
 * | a shared formula          | its cells              | each character it is written out with        |
 * | a rule's formulas         | rules x ranges         | each character moved, twice what it takes    |
 * | ranges of a rule          | rules x ranges         | each range, whenever it is looked at         |
 * | rules checked again       | rules x problems       | never: `read/check.ts` checks each thing once |
 * | relationships             | parts x relationships  | each when it is read, and when gone through  |
 * | rows a drawing goes over  | drawings x rows        | each row and column gone over                |
 * | rows a filter goes over   | filters x rows x columns | each cell compared                         |
 * | styles                    | formats x their parts  | each once, whatever refers to it             |
 * | columns of tables         | tables x columns       | each when its name is made or compared       |
 * | written XML               | everything above       | each character, until it is packed           |
 * | cells that are computed   | rows x columns         | each, `TAKES` of `computing.ts`              |
 * | values of formulas        | formulas x their cells | the engine: `maxBytes`, `maxSteps`           |
 * | cells under rules         | rules x ranges x ranges | each part of a range that is left           |
 */
import { tooLarge } from './errors.js';

export interface BudgetLimits {
  /** Bytes, about */
  memory: number;
  /** Steps: a tag of XML, a few characters of a formula, … */
  work: number;
  /** Milliseconds, on the machine it runs on (`Pace`); 0 or `Infinity` for no limit */
  time: number;
}

/**
 * More than a workbook of a million cells takes, though not one of a million
 * formulas when it is written: the engine needs about 1 kB for each. With
 * this much counted a program with 1 GB of memory still has room.
 *
 * A step is something like 0.1 µs, so `work` is generous: some minutes. It
 * ends what has no end; `time` is what there is to wait for.
 */
export const DEFAULT_BUDGET: Readonly<BudgetLimits> = Object.freeze({ memory: 700e6, work: 2e9, time: 60_000 });

/** About how many bytes things take */
export const COST = {
  /** An element, without its attributes */
  node: 120,
  /** The attributes of one, when it has any, and each of them; both without their text */
  attributes: 200,
  attribute: 80,
  /** A text, without its characters */
  text: 40,
  /** A small object, or an entry of a map or a set */
  item: 100,
  /** A range, and the part of it that is on the sheet */
  range: 600,
  /** Each character of a list, taken apart */
  split: 16,
  /** A stored cell and its copy in the checked result */
  cell: 230,
  /** Each character of a text in a rule or another object, with its copies until the result is checked */
  copied: 4,
} as const;

/** About how many steps things take */
export const WORK = {
  /** Taking a part out of the archive, however small it is */
  part: 1000,
  /** A tag of XML */
  tag: 2,
  /** A cell, whatever is in it */
  cell: 20,
  /** Each character of a formula that is taken apart, looked up and put together again */
  formula: 2,
  /** The name of a column of a table */
  column: 5,
  /** Each character of a formula whose references are moved */
  move: 1,
} as const;

export class Budget {
  private _memory = 0;
  private _work = 0;
  readonly limits: Readonly<BudgetLimits>;

  constructor(limits: Partial<BudgetLimits> = {}) {
    this.limits = { memory: limits.memory ?? DEFAULT_BUDGET.memory, work: limits.work ?? DEFAULT_BUDGET.work, time: (limits.time ?? DEFAULT_BUDGET.time) || Infinity };
  }

  /** Count memory that is taken, and kept. */
  spend(bytes: number): void {
    this._memory += bytes;
    const { memory } = this.limits;
    if (this._memory > memory) throw tooLarge(`it takes more than about ${memory} bytes of memory`, { name: 'memory', most: memory });
  }

  /** Count a text that is kept, and give it back: each character once more while it is put together. */
  text(text: string): string {
    this.spend(COST.text + 2 * text.length);
    return text;
  }

  /** What was counted as taken is free again. */
  release(bytes: number): void {
    this._memory -= bytes;
  }

  /** Bytes that are left */
  get left(): number {
    return this.limits.memory - this._memory;
  }

  /** Steps that are left */
  get stepsLeft(): number {
    return this.limits.work - this._work;
  }

  /** Count steps of work. */
  work(steps: number): void {
    this._work += steps;
    const { work } = this.limits;
    if (this._work > work) throw tooLarge(`it takes more than ${work} steps`, { name: 'work', most: work });
  }

  /** For work that keeps nothing of what it builds but a result with limits of its own. */
  async lend<T>(work: () => T | Promise<T>): Promise<T> {
    const before = this._memory;
    try {
      return await work();
    } finally {
      this._memory = before;
    }
  }
}
