/**
 * Decimal digits of a number, for rounding as Excel does: on the 15
 * significant digits it keeps, half away from zero, so 1.005 is 1.01.
 */
export interface Decimal {
  /** Significant digits without trailing zeros; empty for zero */
  digits: string;
  /** How many of them are before the decimal point (negative: zeros after it) */
  point: number;
}

export function decimalOf(value: number): Decimal {
  const [mantissa, exponent] = Math.abs(value).toExponential(14).split('e');
  const digits = mantissa.replace('.', '').replace(/0+$/, '');
  return { digits, point: digits === '' ? 0 : Number(exponent) + 1 };
}

/** The decimal string of digits, one more in its last place. */
function increment(digits: string): string {
  const nines = /9*$/.exec(digits)![0].length;
  const head = digits.slice(0, digits.length - nines);
  const next = head === '' ? '1' : head.slice(0, -1) + String(Number(head[head.length - 1]) + 1);
  return next + '0'.repeat(nines);
}

/** Rounded to `places` decimals: the whole part (empty for 0) and exactly `places` digits after the point. */
export function roundDecimal({ digits, point }: Decimal, places: number): { whole: string; fraction: string } {
  const keep = point + places;
  if (keep < 0) digits = '';
  else if (keep < digits.length) {
    const up = digits[keep] >= '5';
    digits = digits.slice(0, keep);
    if (up) {
      digits = increment(digits);
      point += digits.length - keep;
    }
  }
  if (digits === '') return { whole: '', fraction: '0'.repeat(places) };
  return {
    whole: point > 0 ? digits.slice(0, point).padEnd(point, '0') : '',
    fraction: (point > 0 ? digits.slice(point) : '0'.repeat(-point) + digits).padEnd(places, '0'),
  };
}

/** The point of a number moved: `shift` 2 is a hundred times as much. */
export const shifted = ({ digits, point }: Decimal, shift: number): Decimal => ({ digits, point: digits === '' ? 0 : point + shift });

/** A number without its sign with exactly `places` decimals (`toFixed()`, but rounded as above). */
export function fixedText(number: Decimal, places: number): string {
  const { whole, fraction } = roundDecimal(number, places);
  return `${whole || '0'}${fraction && `.${fraction}`}`;
}

/** The same with an exponent, `1.50e-7` (`toExponential()`). */
export function exponentialText(number: Decimal, places: number): string {
  let exponent = number.digits === '' ? 0 : number.point - 1;
  let mantissa = fixedText(shifted(number, -exponent), places);
  // 9.99 rounded to 10.0 is 1.00 of the next exponent
  if (mantissa.startsWith('10')) {
    exponent++;
    mantissa = fixedText({ digits: '1', point: 1 }, places);
  }
  return `${mantissa}e${exponent < 0 ? '-' : '+'}${Math.abs(exponent)}`;
}
