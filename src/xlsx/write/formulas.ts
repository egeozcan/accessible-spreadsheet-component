/** Formula text of the grid as files have it (`../formulas.ts` says what differs). */
import { type Token, MAX_FORMULA_LENGTH, formatStruct, functionKey, parseFormula, tokenizeFormula } from '../../engine/parser.js';
import { type CellCoord, coordToRef } from '../../types.js';
import { fileSheetPrefix } from '../references.js';
import { Analysis, Rewriter, isIntersection, words } from '../formulas.js';
import { fits } from './signatures.js';

/** Functions Excel marks as newer than its file format. */
const FUTURE = words(`
  ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW
  CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH
  COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DETECTLANGUAGE DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE FILTERXML
  FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE
  GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV
  MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTOF
  PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN
  SEC SECH SEQUENCE SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S STOCKHISTORY SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN
  TEXTSPLIT TOCOL TOROW TRANSLATE TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST`);
const FUTURE_SHEET = words('FILTER SORT');

/** Functions of ours that Excel doesn't have. */
const OWN = words('FLATTEN HAS HASALL HASANY');

/** What is known of the workbook when its formulas are written. */
export interface WriteNames {
  /** Functions of the host, which Excel doesn't have, by name in upper case */
  isCustom(name: string): boolean;
  hasFunction(name: string): boolean;
  isMany(name: string): boolean;
  hasName(name: string): boolean;
  /** What a table is called in the file; null when there is none */
  tableFor(name: string): string | null;
  /** What a column of a table is called in the file; undefined when it has none: Excel refuses a file with a formula that names it */
  columnFor(table: string, column: string): string | undefined;
  hasSheet(name: string): boolean;
  /** What a name is called in the file; null when it is the same */
  nameFor(name: string): string | null;
}

export type WriteFormula =
  /** `array`: write it as a dynamic array formula, for it may give several values */
  | { text: string; array: boolean }
  /** Its value has to do: Excel doesn't have these functions, or would refuse the formula */
  | { text: null; reason: 'functions' | 'unsupported'; functions: string[] };

/** Error codes there are in every version of Excel. */
const CLASSIC_ERRORS = words('#DIV/0! #N/A #NAME? #NUM! #REF! #VALUE!');
/** Characters of a text in a formula: a longer one has to be put together */
const MAX_LITERAL = 255;

/** A text as a formula has it. */
export function textLiteral(text: string): string {
  const parts: string[] = [];
  // Bound: once over the text
  for (let at = 0; at < text.length || at === 0; ) {
    let end = Math.min(text.length, at + MAX_LITERAL);
    // Two halves of one character stay together
    if (end < text.length && /[\ud800-\udbff]/.test(text[end - 1])) end--;
    parts.push(`"${text.slice(at, end).replace(/"/g, () => '""')}"`);
    if (end === 0) break;
    at = end;
  }
  return parts.length === 1 ? parts[0] : `(${parts.join('&')})`;
}

/**
 * A formula of the grid (starting with `=`) as files have it.
 *
 * @param table - The table the cell is in, by name
 * @param spills - Whether its result takes more than its own cell
 */
export function writeFormula(formula: string, names: WriteNames, table?: string, spills = false): WriteFormula {
  const refused = (reason: 'functions' | 'unsupported', functions: string[] = []): WriteFormula => ({ text: null, reason, functions });
  const body = formula.replace(/^=/, '');
  let tokens: Token[];
  let analysis: Analysis;
  try {
    parseFormula(body);
    tokens = tokenizeFormula(body);
    analysis = new Analysis(tokens, names.isMany);
  } catch {
    return refused('unsupported');
  }
  if (analysis.invalid) return refused('unsupported');
  const own = new Set<string>();
  const out = new Rewriter(body, tokens);
  let inArray = false;
  // Bound, here and below: the length of a formula, which who asks counts
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    const next = tokens[i + 1]?.type;
    if (token.type === 'FUNC') {
      const source = out.source(i);
      const name = token.value;
      // A data table is no formula in a file, and can't be part of one (`dataTableOf()`)
      if (name === 'TABLE') return refused('unsupported');
      if (analysis.variables.has(i)) out.replaced.set(i, `_xlpm.${source}`);
      else if (names.isCustom(name) || OWN.has(name)) own.add(name);
      else if (names.hasFunction(name) || !names.hasName(source)) {
        if (!fits(analysis, i)) return refused('unsupported');
        out.replaced.set(i, fileFunction(name));
      } else out.replaced.set(i, names.nameFor(source) ?? source);
    } else if (token.type === 'NAME') {
      const { value } = token;
      const key = functionKey(value);
      if (analysis.variables.has(i)) out.replaced.set(i, `_xlpm.${value}`);
      else if (names.tableFor(value) !== null) {
        out.replaced.set(i, names.tableFor(value)!);
        if (next !== 'STRUCT') out.after.set(i, '[]');
      } else if (next === 'STRUCT') return refused('unsupported');
      else if (names.hasName(value)) out.replaced.set(i, names.nameFor(value) ?? value);
      else if (names.isCustom(key) || OWN.has(key)) own.add(key);
      else if (names.hasFunction(key)) out.replaced.set(i, `_xleta.${key}`);
    } else if (token.type === 'STRUCT') {
      const named = tokens[i - 1]?.type === 'NAME' && tokens[i - 1].end === token.start;
      const of = named ? tokens[i - 1].value : table;
      const as = of === undefined ? null : names.tableFor(of);
      if (as === null) return refused('unsupported');
      const [from, to] = [token.struct!.from, token.struct!.to].map((c) => (c === undefined ? undefined : names.columnFor(of!, c)));
      if ((token.struct!.from !== undefined && from === undefined) || (token.struct!.to !== undefined && to === undefined)) return refused('unsupported');
      out.replaced.set(i, (named ? '' : as) + fileStruct({ ...token.struct!, from, to }));
    } else if (token.type === 'REF') {
      if (token.ref?.sheet !== undefined && !names.hasSheet(token.ref.sheet)) return refused('unsupported');
      out.replaced.set(i, (token.ref?.sheet === undefined ? '' : fileSheetPrefix(token.ref.sheet)) + token.value);
      if (next === 'HASH') {
        out.before.set(i, '_xlfn.ANCHORARRAY(');
        out.replaced.set(i + 1, ')');
      }
    } else if (token.type === 'LBRACE' || token.type === 'RBRACE') inArray = token.type === 'LBRACE';
    else if (token.type === 'STRING' && token.value.length > MAX_LITERAL) {
      if (inArray) return refused('unsupported');
      out.replaced.set(i, textLiteral(token.value));
    } else if (token.type === 'ERROR') {
      if (!CLASSIC_ERRORS.has(token.value)) return refused('unsupported');
      if (next === 'HASH') out.replaced.set(i + 1, '');
    }
  }
  if (own.size > 0) return refused('functions', [...own]);

  // Written as an ordinary formula, `@` is what it does anyway; where there is none, more than one value is wanted
  const meant = new Set<number>();
  let array = spills;
  for (const { from, kind } of analysis.findings) {
    if (kind === 'one' && isIntersection(tokens[from - 1])) meant.add(from - 1);
    else array = true;
  }
  tokens.forEach((token, i) => {
    if (!isIntersection(token)) return;
    if (!array && meant.has(i)) out.replaced.set(i, '');
    else {
      out.replaced.set(i, '_xlfn.SINGLE(');
      const end = operandEnd(tokens, i + 1, analysis) - 1;
      out.after.set(end, `${out.after.get(end) ?? ''})`);
    }
  });
  const text = out.text();
  return text.length > MAX_FORMULA_LENGTH ? refused('unsupported') : { text, array };
}

/** The input cells of a formula that is a data table and nothing else (`=TABLE(B1, B2)`), as plain references; undefined for one left out. */
export function dataTableOf(formula: string): { row?: string; col?: string } | null {
  if (!/^=\s*TABLE\(/i.test(formula)) return null;
  let node;
  try {
    node = parseFormula(formula.replace(/^=/, ''));
  } catch {
    return null;
  }
  if (node.t !== 'call' || node.name !== 'TABLE' || node.args.length < 2 || node.args.length > 4) return null;
  const [row, col] = node.args.slice(0, 2).map((arg) => (arg === null ? undefined : arg.t === 'ref' && arg.ref.sheet === undefined && arg.ref.kind === 'cell' ? coordToRef(arg.ref.start as CellCoord) : null));
  if (row === null || col === null || (row ?? col) === undefined) return null;
  return { row, col };
}

/** Where the operand that starts at `i` ends, signs in front and ranges included. */
function operandEnd(tokens: Token[], i: number, analysis: Analysis): number {
  // Bound, here and below: the tokens of a formula
  while (tokens[i].type === 'OPERATOR') i++;
  for (;;) {
    if (tokens[i].type === 'FUNC') i++;
    const bracket = analysis.brackets.get(i);
    i = bracket ? bracket.close + 1 : i + 1;
    while (['HASH', 'STRUCT', 'LPAREN'].includes(tokens[i].type)) i = tokens[i].type === 'LPAREN' ? analysis.brackets.get(i)!.close + 1 : i + 1;
    if (tokens[i].type !== 'COLON') return i;
    i++;
  }
}

/** A function's name with the prefix files have it with. */
export function fileFunction(name: string): string {
  return FUTURE_SHEET.has(name) ? `_xlfn._xlws.${name}` : FUTURE.has(name) ? `_xlfn.${name}` : name;
}

function fileStruct(struct: NonNullable<Token['struct']>): string {
  const { items, from, to } = struct;
  if (items.length !== 1 || items[0] !== 'row') return formatStruct(struct);
  if (from === undefined) return '[#This Row]';
  const column = (name: string) => `[${name.replace(/['[\]#@]/g, "'$&")}]`;
  return `[[#This Row],${column(from)}${from === to ? '' : `:${column(to!)}`}]`;
}
