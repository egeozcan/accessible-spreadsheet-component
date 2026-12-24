/**
 * What Excel takes as arguments of its functions. A formula it couldn't
 * have been typed as makes it repair the file, which drops the formula and
 * may drop more: `IF(1)`, `COUNTIF({1,2},1)`. The grid is more patient, so
 * this is Excel's own list, not that of the engine (a test compares them).
 */
import type { Token } from '../../engine/parser.js';
import { type Analysis, type Segment, plainFunction, words } from '../formulas.js';

const MOST = 255;

/** Functions by how many arguments they take; `1-255`: that many, `odd` or `even` ones only */
const ARITIES: Readonly<Record<string, string>> = {
  0: 'FALSE NA NOW PI RAND TODAY TRUE',
  '0-1': 'COLUMN ROW SHEET SHEETS',
  '0-5': 'RANDARRAY',
  1: `ABS ACOS ACOSH ACOT ACOTH ANCHORARRAY ARABIC AREAS ASC ASIN ASINH ATAN ATANH BAHTTEXT BIN2DEC CHAR CLEAN CODE COLUMNS COS COSH COT COTH COUNTBLANK CSC CSCH DATEVALUE DAY DBCS DEGREES
    DETECTLANGUAGE ENCODEURL ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EVEN EXP FACT FACTDOUBLE FISHER FISHERINV FORMULATEXT GAMMA GAMMALN GAMMALN.PRECISE GAUSS HEX2DEC HOUR IMABS IMAGINARY
    IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMEXP IMLN IMLOG10 IMLOG2 IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMTAN INFO INT ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL
    ISNA ISNONTEXT ISNUMBER ISODD ISOMITTED ISOWEEKNUM ISREF ISTEXT LEN LENB LN LOG10 LOWER MDETERM MINUTE MINVERSE MONTH MUNIT N NORM.S.INV NORMSDIST NORMSINV NOT OCT2DEC ODD PHI PHONETIC
    PROPER RADIANS ROWS SEC SECH SECOND SIGN SIN SINGLE SINH SQRT SQRTPI T TAN TANH TIMEVALUE TRANSPOSE TRIM TYPE UNICHAR UNICODE UPPER VALUE YEAR`,
  '1-2': `ARRAYTOTEXT BIN2HEX BIN2OCT CEILING.PRECISE CELL DEC2BIN DEC2HEX DEC2OCT DELTA DOLLAR ERF FLOOR.PRECISE GESTEP HEX2BIN HEX2OCT HYPERLINK INDIRECT IRR LEFT LEFTB LOG OCT2BIN OCT2HEX
    RIGHT RIGHTB ROMAN TRUNC VALUETOTEXT WEEKDAY WEEKNUM`,
  '1-3': 'CEILING.MATH FIXED FLOOR.MATH NUMBERVALUE TOCOL TOROW TRANSLATE TRIMRANGE UNIQUE',
  '1-4': 'GROWTH LINEST LOGEST SEQUENCE SORT TREND',
  '1-5': 'IMAGE',
  '1-255': `AND AVEDEV AVERAGE AVERAGEA CONCAT CONCATENATE COUNT COUNTA DEVSQ GCD GEOMEAN HARMEAN HSTACK IMPRODUCT IMSUM KURT LAMBDA LCM MAX MAXA MEDIAN MIN MINA MODE MODE.MULT MODE.SNGL OR
    PRODUCT SKEW SKEW.P STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA SUM SUMPRODUCT SUMSQ VAR VAR.P VAR.S VARA VARP VARPA VSTACK XOR`,
  2: `ATAN2 BESSELI BESSELJ BESSELK BESSELY BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING CHIDIST CHIINV CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHITEST COMBIN COMBINA
    CORREL COUNTIF COVAR COVARIANCE.P COVARIANCE.S DAYS DECIMAL DOLLARDE DOLLARFR EDATE EFFECT EOMONTH EXACT F.TEST FILTERXML FLOOR FREQUENCY FTEST FVSCHEDULE IFERROR IFNA IMDIV IMPOWER IMSUB
    INTERCEPT LARGE MMULT MOD MROUND NOMINAL NORM.S.DIST PEARSON PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERMUT PERMUTATIONA POWER QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT
    RANDBETWEEN REPT ROUND ROUNDDOWN ROUNDUP RSQ SLOPE SMALL STEYX SUMX2MY2 SUMX2PY2 SUMXMY2 T.DIST.2T T.DIST.RT T.INV T.INV.2T TEXT TINV TRIMMEAN`,
  '2-3': `AVERAGEIF BASE COMPLEX DAYS360 DROP FILTER FIND FINDB IF LOOKUP MATCH NETWORKDAYS PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC RANK RANK.AVG RANK.EQ REGEXTEST SEARCH SEARCHB SUMIF
    TAKE WORKDAY WRAPCOLS WRAPROWS XIRR YEARFRAC Z.TEST ZTEST`,
  '2-4': 'EXPAND INDEX NETWORKDAYS.INTL REGEXEXTRACT WORKDAY.INTL XMATCH',
  '2-5': 'ADDRESS',
  '2-6': 'TEXTAFTER TEXTBEFORE TEXTSPLIT',
  '2-255': 'CHOOSE CHOOSECOLS CHOOSEROWS MAP NPV SORTBY SUBTOTAL',
  '2-255 even': 'COUNTIFS GETPIVOTDATA IFS',
  3: `BINOM.INV CHISQ.DIST CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT CRITBINOM DATE DATEDIF DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP EXPON.DIST
    EXPONDIST F.DIST.RT F.INV F.INV.RT FDIST FINV FORECAST FORECAST.LINEAR GAMMA.INV GAMMAINV LOGINV LOGNORM.INV LOGNORMDIST MAKEARRAY MID MIDB MIRR NEGBINOMDIST NORM.INV NORMINV PDURATION
    POISSON POISSON.DIST REDUCE RRI SCAN SLN STANDARDIZE T.DIST TBILLEQ TBILLPRICE TBILLYIELD TDIST TIME XNPV`,
  '3-4': 'BINOM.DIST.RANGE COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD HLOOKUP PROB SUBSTITUTE VLOOKUP',
  '3-5': 'BETA.INV BETADIST BETAINV FV NPER OFFSET PMT PV REGEXREPLACE',
  '3-6': 'RATE XLOOKUP',
  '3-8': 'GROUPBY',
  '3-255': 'AGGREGATE SWITCH TEXTJOIN',
  '3-255 odd': 'AVERAGEIFS LET MAXIFS MINIFS SUMIFS',
  4: 'BINOM.DIST BINOMDIST F.DIST GAMMA.DIST GAMMADIST HYPGEOMDIST ISPMT LOGNORM.DIST NEGBINOM.DIST NORM.DIST NORMDIST REPLACE REPLACEB SERIESSUM SYD T.TEST TTEST WEIBULL WEIBULL.DIST',
  '4-5': 'ACCRINTM DB DDB DISC INTRATE PRICEDISC RECEIVED YIELDDISC',
  '4-6': 'BETA.DIST IPMT PPMT',
  '4-11': 'PIVOTBY',
  5: 'HYPGEOM.DIST',
  '5-6': 'DURATION MDURATION PRICEMAT YIELDMAT',
  '5-7': 'VDB',
  6: 'CUMIPMT CUMPRINC',
  '6-7': 'AMORDEGRC AMORLINC PRICE YIELD',
  '6-8': 'ACCRINT',
  '7-8': 'ODDLPRICE ODDLYIELD',
  '8-9': 'ODDFPRICE ODDFYIELD',
};

/** Where a function wants cells, not values: `r` for each such argument, `-` for another; those after `|` over and over */
const REFERENCES: Readonly<Record<string, string>> = {
  'r|-': 'ANCHORARRAY AREAS COLUMN COUNTBLANK COUNTIF FORMULATEXT ISFORMULA OFFSET PHONETIC ROW',
  'r-r|-': 'AVERAGEIF DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP SUMIF',
  '|r-': 'COUNTIFS',
  'r|r-': 'AVERAGEIFS MAXIFS MINIFS SUMIFS',
  '-r|-': 'CELL GETPIVOTDATA RANK RANK.AVG RANK.EQ',
  '-|r': 'SUBTOTAL',
};

/** Functions whose result can be cells */
const GIVES_REFERENCES = words('ANCHORARRAY CHOOSE DROP IF IFS INDEX INDIRECT LAMBDA LET OFFSET SINGLE SWITCH TAKE TRIMRANGE XLOOKUP');

const byFunction = (lists: Readonly<Record<string, string>>): ReadonlyMap<string, string> => new Map(Object.entries(lists).flatMap(([of, names]) => [...words(names)].map((name) => [name, of] as const)));
let arities: ReadonlyMap<string, string> | null = null;
let references: ReadonlyMap<string, string> | null = null;

/** How many arguments a function takes in Excel; undefined for one it doesn't have, as far as is known here. */
export function arityOf(name: string): { min: number; max: number; step: 1 | 2 } | undefined {
  const text = (arities ??= byFunction(ARITIES)).get(name);
  if (text === undefined) return undefined;
  const [, min, max = min, parity] = /^(\d+)(?:-(\d+))?( odd| even)?$/.exec(text)!;
  return { min: Number(min), max: Number(max), step: parity ? 2 : 1 };
}

/** Whether something can be cells: a value, or what is calculated, never is. */
function canRefer({ tokens, brackets }: Pick<Analysis, 'tokens' | 'brackets'>, { from, to, operator }: Segment): boolean {
  if (operator) return false;
  // Bound: the length of the formula
  while (from < to && tokens[from].type === 'OPERATOR') from++;
  const token: Token = tokens[from];
  if (from === to) return true;
  switch (token.type) {
    case 'REF':
    case 'NAME':
    case 'STRUCT':
      return true;
    case 'ERROR':
      return token.value === '#REF!';
    case 'LPAREN': {
      const { segments } = brackets.get(from)!;
      return canRefer({ tokens, brackets }, segments[0]);
    }
    case 'FUNC': {
      const name = plainFunction(token.value);
      return GIVES_REFERENCES.has(name) || arityOf(name) === undefined;
    }
    default:
      return false;
  }
}

/** Whether Excel takes a call, whose function is the token at `i`, as it is. */
export function fits(analysis: Analysis, i: number): boolean {
  const name = plainFunction(analysis.tokens[i].value);
  const arity = arityOf(name);
  if (!arity) return true;
  const { segments } = analysis.brackets.get(i + 1)!;
  const count = segments.length === 1 && segments[0].from === segments[0].to ? 0 : segments.length;
  if (count < arity.min || count > Math.min(arity.max, MOST) || (count - arity.min) % arity.step !== 0) return false;
  const places = (references ??= byFunction(REFERENCES)).get(name);
  if (places === undefined || count === 0) return true;
  const [first, rest] = places.split('|');
  return segments.every((segment, at) => (first[at] ?? rest[(at - first.length) % rest.length]) === '-' || canRefer(analysis, segment));
}
