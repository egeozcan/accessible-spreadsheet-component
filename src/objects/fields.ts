/** Reading the fields of a stored object: each reader reports a wrong value with its path and gives undefined. */
import { MAX_FORMULA_LENGTH } from '../engine/parser.js';
import { field } from './collection.js';
import { type NormalizeContext, isObjectId } from './kind.js';

type Input = Record<string, unknown>;

export interface FieldReader {
  id(): string | undefined;
  flag(key: string): boolean | undefined;
  /** A number from `min` to `max`; required unless `optional` */
  number(key: string, min: number, max: number, optional?: boolean): number | undefined;
  oneOf<T extends string>(key: string, values: readonly T[], fallback?: T): T | undefined;
  text(key: string, max: number): string | undefined;
  /** A formula with its `=` */
  formula(key: string): string | undefined;
  color(key: string): string | undefined;
}

export function fieldReader(input: Input, ctx: NormalizeContext, path = ctx.path): FieldReader {
  const bad = (key: string, message: string): undefined => {
    ctx.problem(`${path}.${key}`, message);
    return undefined;
  };
  return {
    id() {
      const id = field(input, 'id');
      return isObjectId(id) ? id : bad('id', 'must be 1 to 64 letters, digits, _ or -');
    },
    flag(key) {
      const value = field(input, key);
      return value === undefined || typeof value === 'boolean' ? value : bad(key, 'must be true or false');
    },
    number(key, min, max, optional = false) {
      const value = field(input, key);
      if (value === undefined && optional) return undefined;
      if (typeof value === 'number' && Number.isFinite(value) && value >= min && value <= max) return value;
      return bad(key, `must be a number from ${min} to ${max}`);
    },
    oneOf(key, values, fallback) {
      const value = field(input, key);
      if (value === undefined && fallback !== undefined) return fallback;
      return values.includes(value as never) ? (value as (typeof values)[number]) : bad(key, `must be one of ${values.join(', ')}`);
    },
    text(key, max) {
      const value = field(input, key);
      return value === undefined ? undefined : ctx.check.text(value, `${path}.${key}`, max);
    },
    formula(key) {
      const value = ctx.check.text(field(input, key), `${path}.${key}`, Math.min(ctx.formulaLength, MAX_FORMULA_LENGTH));
      if (value === undefined) return undefined;
      return value.startsWith('=') && value.length > 1 ? value : bad(key, 'must be a formula, with its =');
    },
    color(key) {
      const value = field(input, key);
      return value === undefined ? undefined : ctx.check.color(value, `${path}.${key}`);
    },
  };
}
