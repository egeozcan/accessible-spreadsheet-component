// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { type GridData, colToLetter } from '../../types.js';
import { refToKey, sheetOf } from './what-if-helpers.js';
import { FormulaEngine } from '../formula-engine.js';

/** A loan: B1 rate, B2 years, B3 amount, B5 the payment per year (simple enough to check by hand). */
const LOAN = { B1: '10', B2: '4', B3: '100', B5: '=B3*(1+B1/100)/B2' };

class Book {
  readonly data: GridData;
  readonly engine = new FormulaEngine();

  constructor(cells: Record<string, string>) {
    this.data = sheetOf(cells);
    this.engine.setSheetSize(60, 20);
    this.engine.setData(this.data);
    this.engine.recalculate();
  }

  set(cells: Record<string, string>): this {
    const keys = Object.entries(cells).map(([ref, rawValue]) => {
      const key = refToKey(ref);
      if (rawValue === '') this.data.delete(key);
      else this.data.set(key, { rawValue, displayValue: rawValue, type: 'text' });
      return key;
    });
    this.engine.updateData(this.data, keys);
    this.engine.recalculateAffected(keys);
    return this;
  }

  show(range: string): string[][] {
    const [a, b] = range.split(':').map((ref) => refToKey(ref).split(':').map(Number));
    return Array.from({ length: b[0] - a[0] + 1 }, (_, r) =>
      Array.from({ length: b[1] - a[1] + 1 }, (_, c) => this.data.get(`${a[0] + r}:${a[1] + c}`)?.displayValue ?? '')
    );
  }
}

const TWO = { ...LOAN, D1: '=B5', E1: '1', F1: '2', D2: '100', D3: '200', D4: '400', E2: '=TABLE(B2,B3)' };

describe('TABLE', () => {
  it('puts the row above into one input and the column to the left into the other', () => {
    const book = new Book(TWO);
    expect(book.show('E2:F4')).toEqual([['110', '55'], ['220', '110'], ['440', '220']]);
    expect(book.engine.spillRange('1:4')).toEqual({ rows: 3, cols: 2 });
    // The inputs are as they were
    expect(book.show('B1:B5').flat()).toEqual(['10', '4', '100', '', '27.5']);
  });

  it('has several formulas side by side for values down the left', () => {
    const book = new Book({ ...LOAN, D1: '', E1: '=B5', F1: '=B5*B2', D2: '100', D3: '200', E2: '=TABLE(,B3)' });
    expect(book.show('E2:F3')).toEqual([['27.5', '110'], ['55', '220']]);
  });

  it('has formulas below each other for values across the top', () => {
    const book = new Book({ ...LOAN, D2: '=B5', D3: '=B2', E1: '1', F1: '2', G1: '5', E2: '=TABLE(B2,)' });
    expect(book.show('E2:G3')).toEqual([['110', '55', '22'], ['1', '2', '5']]);
  });

  it('goes to the first blank cell of each axis, and further once that is filled', () => {
    const book = new Book(TWO);
    book.set({ D5: '800', D7: '1' });
    expect(book.show('E2:F6')).toEqual([['110', '55'], ['220', '110'], ['440', '220'], ['880', '440'], ['', '']]);
    book.set({ G1: '10' });
    expect(book.show('E2:G2')).toEqual([['110', '55', '11']]);
    book.set({ D3: '' });
    expect(book.show('E2:G3')).toEqual([['110', '55', '11'], ['', '', '']]);
    expect(new Book({ ...LOAN, D1: '=B5', E2: '=TABLE(B2,B3)' }).show('E2:E2')).toEqual([['#REF!']]);
  });

  it('takes its size as arguments, where a blank cell counts as one', () => {
    const book = new Book({ ...TWO, D3: '', E2: '=TABLE(B2,B3,3,1)' });
    expect(book.show('E2:F4')).toEqual([['110', ''], ['0', ''], ['440', '']]);
    expect(new Book({ ...TWO, E2: '=TABLE(B2,B3,,1)' }).show('E2:F4')).toEqual([['110', ''], ['220', ''], ['440', '']]);
    expect(new Book({ ...TWO, E2: '=TABLE(B2,B3,0)' }).show('E2:E2')).toEqual([['#VALUE!']]);
    expect(new Book({ ...TWO, E2: '=TABLE(B2,B3,1000)' }).show('E2:E2')).toEqual([['#REF!']]);
  });

  it('follows its axes, its formula and what that reads', () => {
    const book = new Book(TWO);
    expect(book.set({ E1: '10' }).show('E2:F2')).toEqual([['11', '55']]);
    expect(book.set({ B1: '0' }).show('E2:F2')).toEqual([['10', '50']]);
    expect(book.set({ B5: '=B3+B2' }).show('E2:F2')).toEqual([['110', '102']]);
    expect(book.set({ D1: '=B3-B2' }).show('E2:F2')).toEqual([['90', '98']]);
    expect(book.set({ B2: '77', B3: '=B2' }).show('E2:F2')).toEqual([['90', '98']]);
    // A formula in between that only now depends on an input
    book.set({ D1: '=B6*2', B6: '1' });
    expect(book.show('E2:F2')).toEqual([['2', '2']]);
    expect(book.set({ B6: '=B2' }).show('E2:F2')).toEqual([['20', '4']]);
    // Filling the blank that ends an axis with a formula at the edge
    const wide = new Book({ ...LOAN, E1: '=B5', D2: '100', D3: '200', E2: '=TABLE(,B3)' });
    expect(wide.set({ F1: '=B5*2' }).show('E2:F3')).toEqual([['27.5', '55'], ['55', '110']]);
  });

  it('follows cells only read for some of its values', () => {
    const book = new Book({ B1: '0', C1: '5', C2: '=C1*2', D1: '=IF(B1=2,C2,1)', E1: '=D1', D2: '1', D3: '2', E2: '=TABLE(,B1)' });
    expect(book.show('E2:E3')).toEqual([['1'], ['10']]);
    expect(book.set({ C1: '6' }).show('E2:E3')).toEqual([['1'], ['12']]);
    expect(book.set({ C2: '=C1*B1' }).show('E2:E3')).toEqual([['1'], ['12']]);
    expect(book.set({ C2: '=C1*B1*10' }).show('E2:E3')).toEqual([['1'], ['120']]);
  });

  it('keeps errors in their cells', () => {
    const book = new Book({ ...TWO, E1: '0', D3: '#N/A' });
    expect(book.show('E2:F4')).toEqual([['#DIV/0!', '55'], ['#DIV/0!', '#N/A'], ['#DIV/0!', '220']].map((r, i) => (i === 1 ? ['#N/A', '#N/A'] : r)));
  });

  it('gives values exactly: text that looks like a number, lists, logical values', () => {
    const book = new Book({ E1: '=TYPE(B1)', F1: '=ROWS(B1)', G1: '=TEXTJOIN("+",TRUE,B1)', D2: '="5"', D3: '={{1;2;3}}', D4: 'TRUE', D5: '=""', E2: '=TABLE(,B1)' });
    expect(book.show('E2:G5')).toEqual([['2', '1', '5'], ['64', '3', '1+2+3'], ['4', '1', 'TRUE'], ['2', '1', '']]);
  });

  it('wants its inputs on its own sheet, one cell each', () => {
    const book = new Book(TWO);
    book.engine.addSheet('Other', sheetOf({ A1: '1' }));
    expect(book.set({ E2: '=TABLE(Other!A1,B3)' }).show('E2:E2')).toEqual([['#REF!']]);
    expect(book.set({ E2: '=TABLE(B1:B2,B3)' }).show('E2:E2')).toEqual([['#REF!']]);
    expect(book.set({ E2: '=TABLE(5,B3)' }).show('E2:E2')).toEqual([['#REF!']]);
    expect(book.set({ E2: '=TABLE(,)' }).show('E2:E2')).toEqual([['#VALUE!']]);
    expect(book.set({ E2: '=TABLE(B2)' }).show('E2:E2')).toEqual([['#VALUE!']]);
    expect(book.set({ E2: '', A1: '=TABLE(B2,B3)' }).show('A1:A1')).toEqual([['#REF!']]);
  });

  it('reads other sheets, which may read the inputs', () => {
    const book = new Book(TWO);
    book.engine.addSheet('Model', sheetOf({ A1: '=Sheet1!B2*1000', A2: '7' }));
    expect(book.set({ D1: '=Model!A1+B3+Model!A2' }).show('E2:F2')).toEqual([['1107', '2107']]);
  });

  it('is #SPILL! with a value in the way, and #CIRC! when its formula reads it', () => {
    const book = new Book({ ...TWO, F3: 'x' });
    expect(book.show('E2:F3')).toEqual([['#SPILL!', ''], ['', 'x']]);
    expect(book.set({ F3: '' }).show('E2:F3')).toEqual([['110', '55'], ['220', '110']]);
    expect(book.set({ D1: '=F3+B2' }).show('E2:E2')).toEqual([['#CIRC!']]);
  });

  it('is #CALC! where one data table would have to be computed for another', () => {
    const book = new Book({ ...TWO, J1: '=SUM(E2:F4)', K1: '=F4', I2: '1', I3: '20', J2: '=TABLE(,B1)' });
    expect(book.show('J2:K3')).toEqual([['#CALC!', '#CALC!'], ['#CALC!', '#CALC!']]);
    // Not when it is the same for all of the other's values
    expect(book.set({ J2: '=TABLE(,C9)' }).show('J2:K3')).toEqual([['1155', '220'], ['1155', '220']]);
  });

  it('works inside a formula', () => {
    expect(new Book({ ...TWO, E2: '=SUM(TABLE(B2,B3))' }).show('E2:E2')).toEqual([['1155']]);
    expect(new Book({ ...TWO, E1: '0', E2: '=IFERROR(TABLE(B2,B3),"-")' }).show('E2:F2')).toEqual([['-', '55']]);
  });

  it('knows spills that are larger for its values', () => {
    // E1 reads I9, which I1's list reaches only when it is long
    const cells = { B1: '2', I1: '=SEQUENCE(B1)', E1: '=I9', F1: '=COUNT(I2:I30)', D2: '3', D3: '9', D4: '12', E2: '=TABLE(,B1)' };
    const result = [['0', '2'], ['9', '8'], ['9', '11']];
    expect(new Book(cells).show('E2:F4')).toEqual(result);
    // Also when that formula comes later, or is written last
    const { I1, ...rest } = cells;
    expect(new Book({ ...rest, I1 }).show('E2:F4')).toEqual(result);
    expect(new Book(rest).set({ I1 }).show('E2:F4')).toEqual(result);
  });

  it('is the same however it is computed', () => {
    const { engine } = new Book(TWO);
    const again = engine.evaluateValue('=TABLE(B2,B3)', undefined, { row: 1, col: 4 }) as { values: unknown[] };
    expect(again.values.map((v) => Math.round(v as number))).toEqual([110, 55, 220, 110, 440, 220]);
    expect(engine.evaluate('=TABLE(B2,B3)', '1:4').displayValue).toBe('110');
  });

  it('stops at the deadline, and is computed later', () => {
    const cells: Record<string, string> = { B1: '1', C1: '=SUM(SEQUENCE(20000))+B1', E1: '=C1' };
    for (let i = 2; i < 60; i++) cells[`D${i}`] = String(i);
    cells.E2 = '=TABLE(,B1)';
    const book = new Book({});
    book.engine.setData(sheetOf(cells));
    book.engine.setDeadline(Date.now() + 5, 'busy');
    book.engine.recalculate();
    expect(book.engine.timedOut).toBe(true);
    book.engine.setDeadline(null);
    book.engine.recalculate();
    expect(book.engine.cellValue('58:4')).toBe(200010000 + 59);
    book.engine.setDeadline(Date.now() + 5);
    expect(() => book.engine.recalculate()).toThrow('deadline');
  });
});

describe('the time a data table takes', () => {
  it('grows with its cells times the formulas between input and result', () => {
    const cells: Record<string, string> = { A1: '1', A2: '1', B1: '=A1+A2' };
    for (let i = 2; i <= 200; i++) cells[`B${i}`] = `=B${i - 1}*1.0001+1`;
    // Much else depends on the input, and is not computed for the table
    for (let i = 1; i <= 2000; i++) cells[`C${i}`] = `=A1+${i}`;
    cells.D1 = '=B200';
    for (let i = 0; i < 50; i++) {
      cells[`${colToLetter(4 + i)}1`] = String(i);
      cells[`D${i + 2}`] = String(i);
    }
    cells.E2 = '=TABLE(A1,A2)';
    const engine = new FormulaEngine();
    engine.setData(sheetOf(cells));
    const start = performance.now();
    engine.recalculate();
    const took = performance.now() - start;
    expect(engine.spillRange('1:4')).toEqual({ rows: 50, cols: 50 });
    expect(engine.cellValue('50:53')).not.toEqual(engine.cellValue('49:53'));
    // Half a million formula evaluations; some 1 s on a laptop
    expect(took).toBeLessThan(10_000);
  }, 30_000);
});
