/**
 * Whether a formula can give several values, told from its text alone. A
 * what-if evaluation asks it which formulas may spill differently when other
 * cells change: the ones that surely can't are not computed for it. When in
 * doubt the answer is yes, which costs time, never a wrong result.
 */
import type { Node } from './parser.js';
import { foldCase } from './values.js';

/** What is known of the functions and names a formula uses. */
export interface ShapeSources {
  /** Whether a function is the host's own, or not known at all */
  isCustom(fn: string): boolean;
  /** Whether a function takes its arguments as one list of values and gives one value */
  isAggregate(fn: string): boolean;
  /** Whether the function is called once per element of an array given as argument `i` */
  lifts(fn: string, i: number): boolean;
  /** The formula a defined name stands for */
  name(name: string): Node | null;
}

export interface FormulaShape {
  /** Its result can have more than one element, given that every cell it reads holds one value */
  array: boolean;
  /** An element of its result can be an array of its own, so that a cell reading one gets several values */
  nested: boolean;
}

/** Built-ins that give one value for one value per argument (or one for whole ranges, as SUMIF does). */
const SCALAR = new Set(
  (
    'ABS ACOS ACOSH AGGREGATE AND ARABIC ARRAYTOTEXT ASIN ASINH ATAN ATAN2 ATANH AVERAGEIF AVERAGEIFS BASE BETA.DIST BETA.INV BIN2DEC BIN2HEX ' +
    'BIN2OCT BINOM.DIST BINOM.INV BINOMDIST BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING CEILING.MATH CEILING.PRECISE CHAR CHISQ.DIST ' +
    'CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CLEAN CODE COMBIN COMBINA CONCATENATE CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CORREL COS COSH ' +
    'COT COUNTIF COUNTIFS COVAR COVARIANCE.P COVARIANCE.S CUMIPMT CUMPRINC DATE DATEDIF DATEVALUE DAY DAYS DAYS360 DB DDB DEC2BIN ' +
    'DEC2HEX DEC2OCT DECIMAL DEGREES DELTA DOLLAR DOLLARDE DOLLARFR EDATE EFFECT EOMONTH ERF ERF.PRECISE ERFC ERFC.PRECISE EVEN EXACT ' +
    'EXP EXPON.DIST EXPONDIST F.DIST F.DIST.RT F.INV F.INV.RT FACT FACTDOUBLE FALSE FIND FIXED FLOOR FLOOR.MATH FLOOR.PRECISE FORECAST ' +
    'FORECAST.LINEAR FV GAMMA GAMMA.DIST GAMMA.INV GAMMALN GAMMALN.PRECISE GAUSS GESTEP HEX2BIN HEX2DEC HEX2OCT HLOOKUP HOUR ' +
    'HYPGEOM.DIST INT INTERCEPT IPMT IRR ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISOWEEKNUM ISPMT ISTEXT ' +
    'LARGE LEFT LEN LN LOG LOG10 LOGNORM.DIST LOGNORM.INV LOWER MATCH MAXIFS MDETERM MID MINIFS MINUTE MIRR MOD MODE MODE.SNGL MONTH ' +
    'MROUND NA NEGBINOM.DIST NETWORKDAYS NOMINAL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST NORMINV NORMSDIST NORMSINV NOT NOW ' +
    'NPER NPV NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODD OR PDURATION PEARSON PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTRANK ' +
    'PERMUT PERMUTATIONA PHI PI PMT POISSON POISSON.DIST POWER PPMT PROPER PV QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT RADIANS RAND ' +
    'RANDBETWEEN RANK RANK.AVG RANK.EQ RATE REPLACE REPT RIGHT ROMAN ROUND ROUNDDOWN ROUNDUP RRI RSQ SEARCH SECOND SIGN SIN SINH SLN ' +
    'SLOPE SMALL SQRT SQRTPI STANDARDIZE STEYX SUBSTITUTE SUBTOTAL SUMIF SUMIFS SUMPRODUCT SYD T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T TAN ' +
    'TANH TEXT TEXTJOIN TIME TIMEVALUE TODAY TRIM TRUE TRUNC UNICHAR UNICODE UPPER VALUE VALUETOTEXT VLOOKUP WEEKDAY WEEKNUM ' +
    'WEIBULL.DIST WORKDAY XIRR XMATCH XNPV XOR YEAR YEARFRAC'
  ).split(' ')
);

/** One value whatever they are given. */
const ALWAYS_ONE = new Set(['ROWS', 'COLUMNS', 'COUNTBLANK', 'ISREF', 'GETPIVOTDATA']);
/** The value of one of their arguments. */
const PICKS = new Set(['IF', 'IFS', 'IFERROR', 'IFNA', 'CHOOSE', 'SWITCH']);
/** Collect what a function gives for each of many elements. */
const PER_ELEMENT = new Set(['LAMBDA', 'MAP', 'BYROW', 'BYCOL', 'REDUCE']);

const MAX_NAME_DEPTH = 16;

export function formulaShape(formula: Node, sources: ShapeSources): FormulaShape {
  let nested = false;
  let names = 0;
  type Bound = ReadonlyMap<string, boolean>;

  const isArray = (node: Node | null, bound: Bound): boolean => {
    if (node === null) return false;
    switch (node.t) {
      case 'num':
      case 'str':
      case 'bool':
      case 'err':
        return false;
      case 'ref':
        return node.ref.kind !== 'cell';
      case 'struct':
        return true;
      case 'name': {
        const local = bound.get(foldCase(node.name));
        if (local !== undefined) return local;
        const meaning = names < MAX_NAME_DEPTH ? sources.name(node.name) : null;
        if (!meaning) return true;
        names++;
        const array = isArray(meaning, new Map());
        names--;
        return array;
      }
      case 'unary': {
        const array = isArray(node.x, bound);
        return node.op === '#' || (node.op !== '@' && array);
      }
      case 'bin': {
        const left = isArray(node.l, bound);
        return isArray(node.r, bound) || left || node.op === ':';
      }
      case 'array':
        for (const row of node.rows) for (const element of row) if (isArray(element, bound)) nested = true;
        return node.rows.length * node.rows[0].length > 1 || nested;
      case 'invoke':
        nested = true;
        return true;
      case 'call':
        return isCallArray(node.name, node.args, bound);
    }
  };

  const isCallArray = (name: string, args: Array<Node | null>, bound: Bound): boolean => {
    if (name === 'LET') {
      const inner = new Map(bound);
      for (let i = 0; i + 1 < args.length; i += 2) {
        const variable = args[i];
        if (variable?.t === 'name') inner.set(foldCase(variable.name), isArray(args[i + 1], inner));
      }
      return isArray(args[args.length - 1] ?? null, inner);
    }
    const arrays = args.map((arg) => isArray(arg, bound));
    if (bound.has(foldCase(name)) || PER_ELEMENT.has(name) || sources.isCustom(name)) {
      nested = true;
      return true;
    }
    if (ALWAYS_ONE.has(name) || sources.isAggregate(name)) return false;
    if (PICKS.has(name)) return arrays.includes(true);
    const lifted = arrays.some((array, i) => array && sources.lifts(name, i));
    if (SCALAR.has(name)) return lifted;
    // One array per element of an array argument (`SEQUENCE({2;3})`)
    if (lifted) nested = true;
    return true;
  };

  const array = isArray(formula, new Map());
  return { array: array || nested, nested };
}
