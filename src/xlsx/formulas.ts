/**
 * Formula text as files have it and as the grid has it, both ways. The
 * language is the same; what differs:
 *
 * - functions newer than Excel 2007 have a prefix (`_xlfn.`, `_xlfn._xlws.`),
 *   as do variables of LET and LAMBDA (`_xlpm.`) and functions passed as
 *   values (`_xleta.`);
 * - `A1#` is `ANCHORARRAY(A1)`, `@x` is `SINGLE(x)`, `[@Price]` is
 *   `Sales[[#This Row],[Price]]`, a table on its own is `Sales[]`;
 * - an ordinary `<f>` never gives more than one value: where a range stands
 *   for a single value, the cell on the formula's row or column is meant.
 *   The grid, like Excel's formula bar, shows that as `@`. A formula that
 *   may give several is written as a dynamic array formula instead.
 *
 * Both directions work on the tokens, so everything else stays as written.
 */
import { registerPureBuiltins } from '../engine/functions.js';
import { MAX_FORMULA_LENGTH, type Token, formatStruct, functionKey, isValidName, parseFormula, sheetPrefix, tokenizeFormula } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';
import { type CellCoord, coordToRef } from '../types.js';

const words = (text: string): ReadonlySet<string> => new Set(text.trim().split(/\s+/));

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

/** Functions that take and give arrays, and that came with them: a formula with one is a dynamic array formula. */
const DYNAMIC = words(`
  BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER GROUPBY HSTACK LAMBDA LET MAKEARRAY MAP PIVOTBY RANDARRAY REDUCE REGEXEXTRACT SCAN SEQUENCE SORT SORTBY STOCKHISTORY TAKE
  TEXTSPLIT TOCOL TOROW TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS XLOOKUP`);
/** Older functions that can give several values. */
const MANY = words('ANCHORARRAY COLUMN FREQUENCY GROWTH INDEX INDIRECT LINEST LOGEST MINVERSE MMULT MODE.MULT MUNIT OFFSET ROW TRANSPOSE TREND');
/** Functions that have always calculated with whole arrays, without being asked to. */
const ARRAY_ARGUMENTS = words('CORREL COVAR FREQUENCY INTERCEPT LOOKUP MDETERM MINVERSE MMULT MODE PEARSON PROB RSQ SLOPE STEYX SUMPRODUCT SUMX2MY2 SUMX2PY2 SUMXMY2 TRANSPOSE XMATCH');
const NO_ARGUMENTS = words('COLUMN FALSE NA NOW PI RAND RANDARRAY ROW SHEET SHEETS TODAY TRUE');

/**
 * How an argument, or a formula, takes a range: as itself (`ref`; but as one
 * value when it is calculated with), as a whole in any case (`array`), as
 * one value (`value`), or as whatever the call stands for does (`inherit`).
 */
type Takes = 'value' | 'ref' | 'array' | 'inherit';

/** The functions the engine evaluates itself, which are not registered with kinds */
const SPECIAL: Readonly<Record<string, readonly Takes[]>> = {
  IF: ['value', 'inherit'],
  IFERROR: ['inherit'],
  IFNA: ['inherit'],
  IFS: ['inherit'],
  CHOOSE: ['value', 'inherit'],
  SWITCH: ['value', 'inherit'],
  INDEX: ['ref', 'value'],
  OFFSET: ['ref', 'value'],
  INDIRECT: ['value'],
  SINGLE: ['ref'],
};

interface Signature {
  /** The first arguments */
  takes: readonly Takes[];
  /** Those after them, over and over */
  rest: readonly Takes[];
  arity?: readonly [number, number];
}

let signatures: Map<string, Signature> | null = null;

function signatureOf(name: string): Signature | undefined {
  if (!signatures) {
    const map = (signatures = new Map<string, Signature>());
    registerPureBuiltins(
      {
        def: (fn, kinds, _run, options) => {
          const [first, rest] = kinds.split('|').map((part) => [...part].map((k): Takes => ('ntv'.includes(k) ? 'value' : 'ref')));
          map.set(fn, { takes: first, rest: rest ?? (first.length > 0 ? first.slice(-1) : ['ref']), arity: options?.arity });
        },
        agg: (fn) => void map.set(fn, { takes: [], rest: ['ref'], arity: [1, 255] }),
      },
      () => 0
    );
    for (const fn in SPECIAL) map.set(fn, { takes: SPECIAL[fn], rest: SPECIAL[fn].slice(-1) });
  }
  return signatures.get(name);
}

function argumentTakes(name: string, index: number): Takes {
  if (DYNAMIC.has(name) || ARRAY_ARGUMENTS.has(name)) return 'array';
  const signature = signatureOf(name);
  if (!signature) return 'ref';
  const { takes, rest } = signature;
  return takes[index] ?? rest[(index - takes.length) % rest.length] ?? 'ref';
}

/** A run of tokens `[from, to)`: a formula, an argument, what is in parentheses. */
interface Segment {
  from: number;
  to: number;
  /** Whether something is calculated in it, outside of its parentheses */
  operator: boolean;
}

interface Bracket {
  close: number;
  segments: Segment[];
}

/** A place where a range, or something that may give one, stands for a single value. */
interface Finding {
  /** The operand's tokens `[from, to)` */
  from: number;
  to: number;
  /**
   * `one`: an ordinary formula takes one value of it.
   * `dynamic`: it says itself that the formula may give several.
   * `constant`: an array constant whose values all reach the result.
   */
  kind: 'one' | 'dynamic' | 'constant';
  /** Whether several values here would be several in the result */
  shown: boolean;
}

/** Goes through a formula's tokens once, knowing what every operand is used for. */
class Analysis {
  readonly brackets = new Map<number, Bracket>();
  readonly root: Segment;
  readonly findings: Finding[] = [];
  /** Tokens that name a variable of LET or LAMBDA */
  readonly variables = new Set<number>();
  /** Calls with a number of arguments the function doesn't take, arrays with something else than constants */
  invalid = false;

  constructor(
    readonly tokens: Token[],
    /** Whether a defined name stands for several cells */
    private readonly _nameIsMany: (name: string) => boolean
  ) {
    this.root = { from: 0, to: tokens.length - 1, operator: false };
    this._pair();
    this._walk(this.root, 'value', true, new Set());
  }

  private _pair(): void {
    const open: Array<{ at: number; segment: Segment; segments: Segment[] }> = [];
    let segment = this.root;
    this.tokens.forEach((token, i) => {
      switch (token.type) {
        case 'LPAREN':
        case 'LBRACE': {
          const inner = { from: i + 1, to: i + 1, operator: false };
          open.push({ at: i, segment, segments: [inner] });
          segment = inner;
          break;
        }
        case 'RPAREN':
        case 'RBRACE': {
          const bracket = open.pop();
          if (!bracket) throw new Error('Unbalanced parentheses');
          segment.to = i;
          this.brackets.set(bracket.at, { close: i, segments: bracket.segments });
          segment = bracket.segment;
          break;
        }
        case 'COMMA': {
          const bracket = open[open.length - 1];
          if (!bracket) throw new Error('Unexpected comma');
          segment.to = i;
          bracket.segments.push((segment = { from: i + 1, to: i + 1, operator: false }));
          break;
        }
        case 'OPERATOR':
          if (token.value !== '@') segment.operator = true;
          break;
      }
    });
    if (open.length > 0) throw new Error('Unbalanced parentheses');
  }

  /** @param shown - Whether every value of an array here would reach the formula's result */
  private _walk(segment: Segment, takes: Exclude<Takes, 'inherit'>, shown: boolean, scope: ReadonlySet<string>): void {
    const here = takes === 'ref' && segment.operator ? 'value' : takes;
    let i = segment.from;
    while (i < segment.to) {
      if (this.tokens[i].type === 'OPERATOR') {
        i++;
        continue;
      }
      const from = i;
      let many = false;
      for (;;) {
        const [next, several] = this._operand(i, here, shown, scope);
        i = next;
        many ||= several;
        if (this.tokens[i]?.type !== 'COLON' || i >= segment.to) break;
        many = true;
        i++;
      }
      if (many && here === 'value') this.findings.push({ from, to: i, kind: 'one', shown });
    }
  }

  /** One operand at `i`: where the next token is, and whether it may be several values. */
  private _operand(i: number, here: 'value' | 'ref' | 'array', shown: boolean, scope: ReadonlySet<string>): [number, boolean] {
    const { tokens } = this;
    const token = tokens[i];
    const next = tokens[i + 1]?.type;
    switch (token.type) {
      case 'REF': {
        if (next === 'HASH') return [i + 2, true];
        const { kind, start, end } = token.ref!;
        return [i + 1, kind === 'cols' || kind === 'rows' || (kind === 'range' && (start.row !== end.row || start.col !== end.col))];
      }
      case 'NAME': {
        if (next === 'STRUCT') return [i + 2, severalCells(tokens[i + 1])];
        if (scope.has(foldCase(token.value))) {
          this.variables.add(i);
          return [i + 1, false];
        }
        return [i + 1, this._nameIsMany(token.value)];
      }
      case 'STRUCT':
        return [i + 1, severalCells(token)];
      case 'LBRACE': {
        const { close, segments } = this.brackets.get(i)!;
        if (segments.some((s) => !constants(tokens, s))) this.invalid = true;
        if (shown && close > i + 2) this.findings.push({ from: i, to: close + 1, kind: 'constant', shown });
        return [close + 1, false];
      }
      case 'LPAREN': {
        const { close, segments } = this.brackets.get(i)!;
        this._walk(segments[0], here, shown, scope);
        return [this._invocations(close + 1, scope), false];
      }
      case 'FUNC': {
        const { close, segments } = this.brackets.get(i + 1)!;
        const many = this._call(i, segments, here, shown, scope);
        return [this._invocations(close + 1, scope), many];
      }
      default:
        return [i + 1, false];
    }
  }

  /** `LAMBDA(x, x + 1)(2)`: the arguments of what was called */
  private _invocations(i: number, scope: ReadonlySet<string>): number {
    while (this.tokens[i]?.type === 'LPAREN') {
      const { close, segments } = this.brackets.get(i)!;
      for (const s of segments) this._walk(s, 'array', false, scope);
      i = close + 1;
    }
    return i;
  }

  private _call(i: number, segments: Segment[], here: 'value' | 'ref' | 'array', shown: boolean, outer: ReadonlySet<string>): boolean {
    const { tokens } = this;
    const name = plainFunction(tokens[i].value);
    const count = segments.length === 1 && segments[0].from === segments[0].to ? 0 : segments.length;
    let scope = outer;
    if (scope.has(foldCase(tokens[i].value))) this.variables.add(i);
    else {
      const arity = signatureOf(name)?.arity;
      if (count === 0 ? !!signatureOf(name) && !NO_ARGUMENTS.has(name) : arity && (count < arity[0] || count > arity[1])) this.invalid = true;
    }
    if (name === 'LET' || name === 'LAMBDA') {
      const bound = segments.slice(0, -1).filter((s, at) => s.to === s.from + 1 && tokens[s.from].type === 'NAME' && (name === 'LAMBDA' || at % 2 === 0));
      scope = new Set([...outer, ...bound.map((s) => foldCase(tokens[s.from].value))]);
    }
    segments.forEach((s, at) => {
      const takes = argumentTakes(name, at);
      const passed = takes === 'inherit' ? here : here === 'array' ? 'array' : takes;
      this._walk(s, passed, shown && (takes === 'inherit' || takes === 'value'), scope);
    });
    if (name === 'LET' || name === 'LAMBDA') {
      this.findings.push({ from: i, to: i + 1, kind: 'dynamic', shown });
      return false;
    }
    if (!DYNAMIC.has(name)) return MANY.has(name) && !this._givesOne(name, segments);
    if (name === 'XLOOKUP' && this._line(segments[2])) return false;
    if (here !== 'value') this.findings.push({ from: i, to: i + 1, kind: 'dynamic', shown });
    return true;
  }

  /** Calls of functions that can give several values, but with these arguments don't. */
  private _givesOne(name: string, segments: Segment[]): boolean {
    const { tokens } = this;
    if (name === 'ROW' || name === 'COLUMN') {
      const [arg] = segments;
      return arg.to === arg.from || (arg.to === arg.from + 1 && tokens[arg.from].ref?.kind === 'cell');
    }
    if (name === 'OFFSET') return segments.length === 3 && segments[0].to === segments[0].from + 1 && tokens[segments[0].from].ref?.kind === 'cell';
    if (name !== 'INDEX') return false;
    // One cell, unless a row or column number is missing or could be 0
    const positions = segments.slice(1, 3);
    const certain = positions.every((s) => {
      const first = tokens[s.from];
      if (first.type === 'NUMBER') return s.to === s.from + 1 && Number(first.value) >= 1;
      return first.type === 'FUNC' && /^X?MATCH$/.test(plainFunction(first.value)) && this.brackets.get(s.from + 1)!.close === s.to - 1;
    });
    return certain && (positions.length === 2 || (positions.length === 1 && this._line(segments[0])));
  }

  /** Whether an argument is plainly one row or one column. */
  private _line(segment: Segment | undefined): boolean {
    if (!segment) return false;
    const first = this.tokens[segment.from];
    if (segment.to === segment.from + 2 && first.type === 'NAME') {
      const { struct } = this.tokens[segment.from + 1];
      return !!struct && struct.from !== undefined && struct.from === struct.to;
    }
    if (segment.to !== segment.from + 1 || !first.ref) return false;
    const { kind, start, end } = first.ref;
    return kind === 'cell' || (kind !== 'rows' && start.col === end.col) || (kind !== 'cols' && start.row === end.row);
  }
}

/** Whether a structured reference can be more than one cell. */
function severalCells({ struct }: Token): boolean {
  return !(struct!.items.length === 1 && struct!.items[0] === 'row' && struct!.from !== undefined && struct!.from === struct!.to);
}

/** Whether part of an array is constants only, as files want it. */
function constants(tokens: Token[], { from, to }: Segment): boolean {
  for (let i = from; i < to; i++) {
    const { type, value } = tokens[i];
    if (type === 'OPERATOR' ? value !== '-' && value !== '+' : !['NUMBER', 'STRING', 'BOOLEAN', 'ERROR', 'SEMICOLON'].includes(type)) return false;
  }
  return true;
}

const PREFIX = /^(?:_xlfn\.|_xlws\.|_xludf\.|_xll\.)+/i;

function plainFunction(name: string): string {
  return name.replace(PREFIX, '');
}

/** What a formula is made of again: each token as it was, but for what was replaced or put around it. */
class Rewriter {
  readonly replaced = new Map<number, string>();
  readonly before = new Map<number, string>();
  readonly after = new Map<number, string>();

  constructor(
    private readonly _body: string,
    private readonly _tokens: Token[]
  ) {}

  source(i: number): string {
    return this._body.slice(this._tokens[i].start, this._tokens[i].end);
  }

  text(): string {
    let out = '';
    let last = 0;
    this._tokens.forEach((token, i) => {
      // Between a function and its parenthesis there may be no space, and there are no no-break spaces
      if (this._tokens[i - 1]?.type !== 'FUNC') out += this._body.slice(last, token.start).replace(/\u00a0/g, ' ');
      out += (this.before.get(i) ?? '') + (this.replaced.get(i) ?? this.source(i)) + (this.after.get(i) ?? '');
      last = token.end;
    });
    return out;
  }
}

// ─── Reading ────────────────────────────────────────────

/** What is known of the workbook when its formulas are read. */
export interface ReadNames {
  /** Whether a function exists, by its name in upper case */
  hasFunction(name: string): boolean;
  /** Whether a defined name stands for several cells */
  isMany(name: string): boolean;
  /** Whether there is a defined name (a LAMBDA can be called by it) */
  hasName(name: string): boolean;
  /** What a name is called here, as read on a sheet (or with one in front); null when it is the same */
  nameFor(name: string, sheet: string): string | null;
  /** What a sheet is called here; null when it is the same, undefined when there is none */
  sheetFor(name: string): string | null | undefined;
}

/** Where a formula is, and how the file says it is to be evaluated. */
export interface ReadPlace {
  sheet: string;
  /** The table the cell is in, by name */
  table?: string;
  /** `plain`: gives one value; `array`: calculates with arrays; `cell`: does so too, but shows only the first value */
  as: 'plain' | 'array' | 'cell';
}

export type ReadFormula =
  | { formula: string; unknown: string[] }
  /** It can't be a formula here: it reads another file, or has something the parser doesn't know */
  | { formula: null; reason: 'external' | 'unsupported' };

const UNSUPPORTED: ReadFormula = { formula: null, reason: 'unsupported' };
const EXTERNAL: ReadFormula = { formula: null, reason: 'external' };
const QUOTED_SHEET = /'((?:[^']|'')+)'!/y;
const SHEET = /([\p{L}_][\p{L}\p{N}_.]*)!/uy;
const NAME = /[\p{L}_\\][\p{L}\p{N}_.\\?]*/uy;

/** `Sales!Rate` and `[0]!Rate` by the name the workbook has for it now; null when that isn't it. */
function unscopeNames(body: string, names: ReadNames): string | null {
  let out = '';
  let changed = false;
  for (let i = 0; i < body.length; ) {
    const c = body[i];
    if (c === '"') {
      const end = body.indexOf('"', i + 1);
      if (end < 0) return null;
      out += body.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    if (body.startsWith('[0]!', i)) {
      i += 4;
      changed = true;
      continue;
    }
    QUOTED_SHEET.lastIndex = SHEET.lastIndex = i;
    const m = c === "'" ? QUOTED_SHEET.exec(body) : SHEET.exec(body);
    if (!m && c === "'") return null;
    if (m) {
      const at = i + m[0].length;
      const sheet = m[1].replace(/''/g, "'");
      NAME.lastIndex = at;
      const name = NAME.exec(body)?.[0];
      if (name && isValidName(name) && body[at + name.length] !== ':') {
        out += names.nameFor(name, sheet) ?? name;
        i = at + name.length;
        changed = true;
      } else {
        out += m[0];
        i = at;
      }
      continue;
    }
    NAME.lastIndex = i;
    const word = NAME.exec(body)?.[0] ?? c;
    out += word;
    i += word.length;
  }
  return changed ? out : null;
}

/**
 * A formula of a file (without `=`) as the grid has it.
 */
export function readFormula(text: string, place: ReadPlace, names: ReadNames): ReadFormula {
  let body = text.replace(/^\s*=/, '');
  if (body.trim() === '' || body.length > MAX_FORMULA_LENGTH * 2) return UNSUPPORTED;
  let tokens: Token[];
  let analysis: Analysis;
  try {
    try {
      tokens = tokenizeFormula(body);
    } catch (e) {
      const unscoped = body.includes('!') ? unscopeNames(body, names) : null;
      if (unscoped === null) return /\[\d+\][^"]*!/.test(body.slice(0, 1000)) ? EXTERNAL : UNSUPPORTED;
      tokens = tokenizeFormula((body = unscoped));
    }
    if (readsAnotherFile(tokens)) return EXTERNAL;
    if (spansSheets(tokens)) return UNSUPPORTED;
    analysis = new Analysis(tokens, names.isMany);
  } catch {
    return UNSUPPORTED;
  }
  const out = new Rewriter(body, tokens);
  const unknown = new Set<string>();
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    if (token.type === 'FUNC') {
      const name = plainFunction(token.value);
      const source = out.source(i).replace(PREFIX, '');
      if (name === 'ANCHORARRAY' || name === 'SINGLE') {
        const { close, segments } = analysis.brackets.get(i + 1)!;
        const [inner] = segments;
        out.replaced.set(i, name === 'SINGLE' ? '@' : '');
        const one = isOneOperand(tokens, inner, analysis);
        if (name === 'ANCHORARRAY' || one) {
          out.replaced.set(i + 1, '');
          out.replaced.set(close, name === 'SINGLE' ? '' : '#');
        }
      } else if (/^_xlpm\./i.test(source)) out.replaced.set(i, source.slice(6));
      else {
        const renamed = names.nameFor(source, place.sheet);
        if (renamed !== null) out.replaced.set(i, renamed);
        else {
          out.replaced.set(i, names.hasName(source) || analysis.variables.has(i) ? source : name);
          if (!analysis.variables.has(i) && !names.hasFunction(name) && !names.hasName(source)) unknown.add(name);
        }
      }
    } else if (token.type === 'NAME') {
      const plain = token.value.replace(/^(?:_xlpm|_xleta)\./i, '');
      const struct = tokens[i + 1]?.type === 'STRUCT';
      if (plain !== token.value) out.replaced.set(i, plain);
      else if (!struct && !analysis.variables.has(i)) {
        const renamed = names.nameFor(token.value, place.sheet);
        if (renamed !== null) out.replaced.set(i, renamed);
      }
    } else if (token.type === 'STRUCT') {
      const struct = { ...token.struct! };
      // A line break in a heading is a space in the column's name
      if (struct.from !== undefined) struct.from = struct.from.replace(/\r?\n/g, ' ');
      if (struct.to !== undefined) struct.to = struct.to.replace(/\r?\n/g, ' ');
      const table = tokens[i - 1]?.type === 'NAME' ? tokens[i - 1].value : null;
      const own = table !== null && place.table !== undefined && foldCase(table) === foldCase(place.table) && struct.items.length === 1 && struct.items[0] === 'row';
      if (own) out.replaced.set(i - 1, '');
      out.replaced.set(i, table !== null && struct.items.length === 0 && struct.from === undefined ? '' : formatStruct(struct));
    } else if (token.type === 'REF' && token.ref!.sheet !== undefined) {
      const sheet = names.sheetFor(token.ref!.sheet);
      if (sheet === undefined) return UNSUPPORTED;
      if (sheet !== null) out.replaced.set(i, sheetPrefix(sheet) + body.slice(token.refStart, token.end));
    }
  }
  if (place.as === 'plain') {
    for (const { from, kind } of analysis.findings) {
      // `ANCHORARRAY(…)` and the like go away: `@` goes in front of what was in it
      if (kind === 'one' && !isIntersection(tokens[from - 1])) out.before.set(from, '@');
    }
  }
  let formula = out.text();
  const several = analysis.findings.some((f) => (place.as === 'cell' ? f.shown && f.kind !== 'dynamic' : place.as === 'plain' && f.kind === 'constant'));
  if (several && !isIntersection(tokens[0])) formula = `@(${formula})`;
  try {
    parseFormula(formula);
  } catch {
    return UNSUPPORTED;
  }
  return { formula: `=${formula}`, unknown: [...unknown] };
}

const isIntersection = (token: Token | undefined) => token?.type === 'OPERATOR' && token.value === '@';

/** Whether what is in parentheses means the same without them after `@`. */
function isOneOperand(tokens: Token[], { from, to, operator }: Segment, analysis: Analysis): boolean {
  if (operator || from >= to || isIntersection(tokens[from])) return false;
  const last = analysis.brackets.get(tokens[from].type === 'FUNC' ? from + 1 : from)?.close ?? from;
  return to === last + 1 || (to === from + 2 && (tokens[from + 1].type === 'STRUCT' || tokens[from + 1].type === 'HASH'));
}

/** `[1]Sheet1!A1`, `'[1]My sheet'!A1`, `[1]!Name` */
function readsAnotherFile(tokens: Token[]): boolean {
  return tokens.some((token, i) => {
    if (token.ref?.sheet?.includes('[')) return true;
    return token.type === 'STRUCT' && tokens[i - 1]?.type !== 'NAME' && /^\[\d+\]$/.test(token.value);
  });
}

/** `Sheet1:Sheet3!A1`, `'Q1:Q4'!A1` */
function spansSheets(tokens: Token[]): boolean {
  return tokens.some((token, i) => {
    if (token.ref?.sheet === undefined) return false;
    if (token.ref.sheet.includes(':')) return true;
    const before = tokens[i - 2];
    return tokens[i - 1]?.type === 'COLON' && (before.type === 'NAME' || before.type === 'NUMBER' || (before.type === 'REF' && before.ref!.sheet === undefined));
  });
}

// ─── Writing ────────────────────────────────────────────

/** What is known of the workbook when its formulas are written. */
export interface WriteNames {
  /** Functions of the host, which Excel doesn't have, by name in upper case */
  isCustom(name: string): boolean;
  hasFunction(name: string): boolean;
  isMany(name: string): boolean;
  hasName(name: string): boolean;
  isTable(name: string): boolean;
  /** Whether a table has these columns: Excel refuses a file with a formula that names others */
  hasColumns(table: string, columns: readonly string[]): boolean;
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
      else if (names.hasFunction(name) || !names.hasName(source)) out.replaced.set(i, fileFunction(name));
      else out.replaced.set(i, names.nameFor(source) ?? source);
    } else if (token.type === 'NAME') {
      const { value } = token;
      const key = functionKey(value);
      if (analysis.variables.has(i)) out.replaced.set(i, `_xlpm.${value}`);
      else if (next === 'STRUCT') continue;
      else if (names.isTable(value)) out.after.set(i, '[]');
      else if (names.hasName(value)) out.replaced.set(i, names.nameFor(value) ?? value);
      else if (names.isCustom(key) || OWN.has(key)) own.add(key);
      else if (names.hasFunction(key)) out.replaced.set(i, `_xleta.${key}`);
    } else if (token.type === 'STRUCT') {
      const named = tokens[i - 1]?.type === 'NAME' && tokens[i - 1].end === token.start;
      const of = named ? tokens[i - 1].value : table;
      const { from, to } = token.struct!;
      if (of === undefined || !names.hasColumns(of, [from, to].filter((c) => c !== undefined))) return refused('unsupported');
      out.replaced.set(i, (named ? '' : table!) + fileStruct(token));
    } else if (token.type === 'REF') {
      if (token.ref?.sheet !== undefined && !names.hasSheet(token.ref.sheet)) return refused('unsupported');
      out.replaced.set(i, body.slice(token.start, token.refStart) + token.value);
      if (next === 'HASH') {
        out.before.set(i, '_xlfn.ANCHORARRAY(');
        out.replaced.set(i + 1, ')');
      }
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

function fileStruct({ struct }: Token): string {
  const { items, from, to } = struct!;
  if (items.length !== 1 || items[0] !== 'row') return formatStruct(struct!);
  if (from === undefined) return '[#This Row]';
  const column = (name: string) => `[${name.replace(/['[\]#@]/g, "'$&")}]`;
  return `[[#This Row],${column(from)}${from === to ? '' : `:${column(to!)}`}]`;
}

/** Whether what a name stands for is several cells or values, and so not one wherever one is wanted. */
export function standsForMany(formula: string, isMany: (name: string) => boolean): boolean {
  try {
    return new Analysis(tokenizeFormula(formula.replace(/^=/, '')), isMany).findings.some((f) => f.shown && f.kind !== 'dynamic');
  } catch {
    return false;
  }
}
